//! Coalescing consecutive cell or row commands into native XLS edits.

use super::super::layout;
use super::{
    CellAssignment, CellIdentity, CellTarget, FileFormat, Kind, NativeValue, Result, TargetArg,
    WRITE_ENTRY_OVERHEAD, Xls, admit_cell_property, cell_state_facts, finish_commit,
    native_edit_error, native_value_error, snapshot_limit, staged_limit,
};
use crate::error::{Code, Error};
use crate::props::Props;
use crate::transaction::{Error as TransactionError, SemanticLimits};
use litchi_core::Position;
use litchi_core::sheet::CellValue;
use litchi_xls::Package;
use litchi_xls::cell_values::{Reference, Selector};
use litchi_xls::sheet_features::{Area, edit::ColumnFormat};
use std::collections::HashMap;
use std::mem::size_of;

mod appearance;
mod payload;

#[derive(Debug, Clone)]
enum Action {
    Set(NativeValue),
    NewRow(layout::LayoutAssignments),
    Merge(Area, bool),
    Prefix(Vec<CellTarget>, bool),
    Column(ColumnFormat),
    Clear,
    Remove,
    Noop,
}

#[derive(Debug, Clone)]
pub(crate) struct Plan {
    target: CellTarget,
    action: Action,
    staged_bytes: usize,
    /// The most this change adds to the payload of the native patch.
    patch_bytes: usize,
    changed: bool,
    /// The authored cell before this run.  Retaining its scalar lets a
    /// signed run prove a cancellation without comparing reserialized
    /// BIFF.  It stays separate from the staged target's current
    /// presence so a remove/reinsert pair cannot turn an absent
    /// coordinate into a false cancellation.
    original: CellProofState,
}

/// A cell as a signed cancellation proof sees it.
///
/// A plan records the cell's state in the original package; the proof
/// then replays the run's actions over it, per coordinate:
///
/// ```text
/// any state      --Set(v)-----------------> Present(v)
/// staged present --Clear------------------> Present(Blank)
/// staged present --Remove-----------------> Absent
/// staged absent  --Clear, Remove or Noop--> unchanged
/// ```
///
/// The run is an exact no-op when every coordinate ends equal to its
/// original state and that state is not `Opaque`.
#[derive(Debug, Clone, PartialEq)]
enum CellProofState {
    /// No authored cell, or an unsigned package, which needs no proof.
    Absent,
    /// An authored cell with this comparable scalar.
    Present(NativeValue),
    /// An authored cell without a comparable scalar, such as a stored
    /// error.  It never proves a cancellation, even when a later
    /// operation happens to leave the coordinate as it found it.
    Opaque,
}

impl CellProofState {
    /// The state of a plan's cell in the original package, which is
    /// recorded only for a signed package.
    fn original(signed: bool, present: bool, value: Option<NativeValue>) -> Self {
        if !(signed && present) {
            return Self::Absent;
        }
        match value {
            Some(value) => Self::Present(value),
            None => Self::Opaque,
        }
    }

    /// Whether the coordinate holds an authored cell.
    const fn is_present(&self) -> bool {
        match self {
            Self::Absent => false,
            Self::Present(_) | Self::Opaque => true,
        }
    }

    /// Whether the state can prove a cancellation.
    const fn is_comparable(&self) -> bool {
        match self {
            Self::Absent | Self::Present(_) => true,
            Self::Opaque => false,
        }
    }
}

impl Plan {
    pub(crate) fn unchanged_format(&self) -> bool {
        !self.changed && matches!(self.action, Action::Column(_) | Action::Prefix(..))
    }

    fn key(&self) -> CellIdentity {
        self.target.identity()
    }

    fn charge(&self) -> usize {
        self.staged_bytes
    }
}

struct Item {
    plan: Plan,
    index: usize,
}

/// One native primary XLS package edit for a run of distinct direct cells.
pub(crate) struct Run {
    base: Xls,
    source: Package,
    edit: litchi_xls::package::edit::Edit,
    items: Vec<Item>,
    /// For each staged cell, whether its latest operation inserted it.
    inserted: HashMap<CellIdentity, bool>,
    staged_bytes: usize,
    patch_bytes: usize,
    max_staged_bytes: usize,
    limits: SemanticLimits,
    max_snapshot_bytes: usize,
    allow_repeated: bool,
}

impl Xls {
    /// Admit a direct scalar cell assignment.  Ranges, queries, sheet
    /// targets, formulas, and empty property sets remain on the ordinary
    /// format handler so their existing resolution and refusal policy is
    /// unchanged.
    pub(crate) fn cell_plan(
        &self,
        target: &TargetArg<'_>,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<Option<Plan>> {
        self.cell_plan_with_source(target, props, limits, None, false)
    }

    fn cell_plan_with_source(
        &self,
        target: &TargetArg<'_>,
        props: &Props<'_>,
        limits: &SemanticLimits,
        source: Option<&litchi_xls::Edit>,
        preflush: bool,
    ) -> Result<Option<Plan>> {
        self.check_outside_run(source)?;
        let result = (|| {
            let Some(path) = target.path() else {
                return Ok(None);
            };
            let Some(step) = path.path().steps().last() else {
                return Ok(None);
            };
            if let Some(plan) = appearance::plan(self, path, props, limits, preflush)? {
                return Ok(Some(plan));
            }
            if let [(key, value)] = props.as_slice()
                && key.eq_ignore_ascii_case("merge")
                && (step.cell_range().is_some() || step.cell_ref().is_some())
            {
                let node = crate::path::resolve::get(&super::Nav::coordinates(self), path)?;
                let text = value.as_text().unwrap_or_default();
                let charge = text.len().max(WRITE_ENTRY_OVERHEAD);
                super::super::structure::admit(1, charge, limits)?;
                let enabled = super::merges::toggle(value);
                let sheet = node.sheet_position();
                let area = match node.item() {
                    super::Item::Range(range) => {
                        let (r, c, end, last) = range.rect;
                        let rect = Area::new(r as u16, c as u16, end as u16, last as u16);
                        if enabled.is_none()
                            && super::super::feature_write::parse_area(text) != Some(rect)
                        {
                            return Ok(None);
                        }
                        rect
                    },
                    super::Item::Cell(cell) if enabled == Some(false) => {
                        let at = cell.at();
                        let Some(rect) = self.cell_merge(sheet, at) else {
                            return Ok(None);
                        };
                        if at != (rect.first_row.into(), rect.first_column.into()) {
                            return Ok(None);
                        }
                        rect
                    },
                    super::Item::Cell(_) => {
                        let Some(rect) = super::super::feature_write::parse_area(text) else {
                            return Ok(None);
                        };
                        rect
                    },
                    _ => return Ok(None),
                };
                let (row, col) = (u32::from(area.first_row), u32::from(area.first_column));
                let exists = self.cell_merge(sheet, (row, col)) == Some(area);
                let add = enabled.unwrap_or(true);
                if !add && !exists {
                    return Ok(None);
                }
                let reference = Reference::new(row, col).map_err(native_value_error)?;
                return Ok(Some(Plan {
                    target: CellTarget {
                        sheet,
                        reference,
                        present: false,
                        formula: false,
                    },
                    action: Action::Merge(area, add),
                    patch_bytes: 0,
                    staged_bytes: charge,
                    changed: add != exists,
                    original: CellProofState::Absent,
                }));
            }
            if step.cell_ref().is_none() {
                if !step.name().eq_ignore_ascii_case("row")
                    || step.index().is_none()
                    || !matches!(path.path().steps(), [sheet, _] if sheet.predicates().is_empty() || (sheet.name().eq_ignore_ascii_case("sheet") && sheet.index().is_some()))
                {
                    return Ok(None);
                }
                let Some((sheet, row, assignments)) = layout::new_row(self, target, props, limits)?
                else {
                    return Ok(None);
                };
                // Row runs have a barrier on either side. Their first
                // column is a unique key within the run.
                let reference = Reference::new(u32::from(row), 0).map_err(native_value_error)?;
                return Ok(Some(Plan {
                    target: CellTarget {
                        sheet,
                        reference,
                        present: false,
                        formula: false,
                    },
                    action: Action::NewRow(assignments),
                    staged_bytes: 16,
                    patch_bytes: 0,
                    changed: false, // determined from the staged row
                    original: CellProofState::Absent,
                }));
            }
            // Leave mixed sheet and cell properties to the ordinary
            // dispatcher so they retain the same diagnostics.
            if super::merges::has_merge(props)
                || super::is_sheet_property(props)
                || super::super::spec::has_link(props)
            {
                return Ok(None);
            }
            let admitted = admit_cell_property(props, limits)?;
            // Formula writes keep the ordinary handler: each one is a
            // removal and an authored Formula, not a scalar staging.
            if matches!(
                admitted.assignment,
                CellAssignment::Noop | CellAssignment::Formula(_) | CellAssignment::Format(_)
            ) {
                return Ok(None);
            }
            let spelling = target;
            let Some((target, current)) = direct_target(self, spelling, limits, source)? else {
                return Ok(None);
            };
            let signed = self.signature() == crate::format::signature::Signature::Signed;
            // A coalesced signed run resolves each command through its
            // staged native edit so later commands see earlier values.
            // The cancellation proof must retain the value from the
            // original package, however; otherwise a changed-then-restored
            // cell would compare against the changed intermediate value
            // and lose the exact signed no-op route.
            let (original_target, original) = if signed && source.is_some() {
                let Some((original_target, original)) =
                    direct_target(self, spelling, limits, None)?
                else {
                    return Ok(None);
                };
                (original_target, original)
            } else {
                (target, signed.then(|| current.clone()).flatten())
            };
            // The ordinary setter checks the ownership of the formula group.
            if target.formula {
                return Ok(None);
            }
            if limits.max_operations() < 1 {
                return Err(operation_limit(1, limits.max_operations()));
            }
            if admitted.staged_bytes > limits.max_staged_bytes() {
                return Err(staged_limit(
                    admitted.staged_bytes,
                    limits.max_staged_bytes(),
                ));
            }
            let changed = match &admitted.assignment {
                CellAssignment::Value(value) => !target.present || current.as_ref() != Some(value),
                CellAssignment::Clear => {
                    target.present && current.as_ref() != Some(&NativeValue::Blank)
                },
                CellAssignment::Formula(_) | CellAssignment::Format(_) | CellAssignment::Noop => {
                    false
                },
            };
            let action = match admitted.assignment {
                CellAssignment::Value(value) => Action::Set(value),
                CellAssignment::Clear => Action::Clear,
                CellAssignment::Formula(_) | CellAssignment::Format(_) | CellAssignment::Noop => {
                    return Ok(None);
                },
            };
            let patch_bytes = payload::change(
                match &action {
                    Action::Set(value) => Some(value),
                    _ => None,
                },
                current.as_ref(),
            );
            Ok(Some(Plan {
                target,
                action,
                staged_bytes: admitted.staged_bytes,
                patch_bytes,
                changed,
                original: CellProofState::original(signed, original_target.present, original),
            }))
        })();
        self.check_outside_run(source).and(result)
    }

    /// Admit a direct cell removal.  An absent coordinate is retained as
    /// an explicit no-op so it still consumes one unified mutation item;
    /// the native edit never receives an invalid absent-cell removal.
    pub(crate) fn remove_plan(
        &self,
        target: &TargetArg<'_>,
        limits: &SemanticLimits,
    ) -> Result<Option<Plan>> {
        self.remove_plan_with_source(target, limits, None)
    }

    /// The plans' own source checks. A coalesced run (`source` is the
    /// run's leaf edit) checks the source when it opens and around its
    /// commit, and each item's resolution and leaf `source_cell` read
    /// still observe the source, so a plan inside a run adds no check
    /// of its own (about five `fstat`s an item on a
    /// file-backed owner).
    fn check_outside_run(&self, source: Option<&litchi_xls::Edit>) -> Result<()> {
        if source.is_some() {
            Ok(())
        } else {
            self.check_source()
        }
    }

    fn remove_plan_with_source(
        &self,
        target: &TargetArg<'_>,
        limits: &SemanticLimits,
        source: Option<&litchi_xls::Edit>,
    ) -> Result<Option<Plan>> {
        self.check_outside_run(source)?;
        let result = (|| {
            let Some(path) = target.path() else {
                return Ok(None);
            };
            let Some(step) = path.path().steps().last() else {
                return Ok(None);
            };
            if step.cell_ref().is_none() {
                return Ok(None);
            }
            let spelling = target;
            let Some((target, current)) = direct_target(self, spelling, limits, source)? else {
                return Ok(None);
            };
            let signed = self.signature() == crate::format::signature::Signature::Signed;
            let (original_target, original) = if signed && source.is_some() {
                let Some((original_target, original)) =
                    direct_target(self, spelling, limits, None)?
                else {
                    return Ok(None);
                };
                (original_target, original)
            } else {
                (target, signed.then(|| current.clone()).flatten())
            };
            if target.formula {
                return Ok(None);
            }
            if limits.max_operations() < 1 {
                return Err(operation_limit(1, limits.max_operations()));
            }
            if WRITE_ENTRY_OVERHEAD > limits.max_staged_bytes() {
                return Err(staged_limit(
                    WRITE_ENTRY_OVERHEAD,
                    limits.max_staged_bytes(),
                ));
            }
            Ok(Some(Plan {
                action: if target.present {
                    Action::Remove
                } else {
                    Action::Noop
                },
                target,
                staged_bytes: WRITE_ENTRY_OVERHEAD,
                patch_bytes: payload::change(None, current.as_ref()),
                changed: target.present,
                original: CellProofState::original(signed, original_target.present, original),
            }))
        })();
        self.check_outside_run(source).and(result)
    }
}

impl Run {
    pub(crate) fn new(
        base: &Xls,
        limits: &SemanticLimits,
        remaining_snapshot: usize,
    ) -> Result<Self> {
        base.check_source_for_write()?;
        let source_bytes = base.retained_source_len();
        let minimum = source_bytes
            .saturating_mul(2)
            .saturating_add(size_of::<litchi_xls::Patch>())
            .saturating_add(size_of::<litchi_xls::package::edit::Edit>());
        if minimum > remaining_snapshot {
            return Err(snapshot_limit(minimum, remaining_snapshot));
        }
        let source = base.editable_package_for_write_with_snapshot_limit(remaining_snapshot)?;
        let edit = source.edit().map_err(native_edit_error)?;
        base.check_source_for_write()?;
        Ok(Self {
            base: base.clone(),
            source,
            edit,
            items: Vec::new(),
            inserted: HashMap::new(),
            staged_bytes: 0,
            patch_bytes: 0,
            max_staged_bytes: limits.max_staged_bytes(),
            limits: *limits,
            max_snapshot_bytes: remaining_snapshot,
            allow_repeated: base.signature() == crate::format::signature::Signature::Signed,
        })
    }

    pub(crate) fn cell_plan(
        &self,
        target: &TargetArg<'_>,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<Option<Plan>> {
        self.base.cell_plan_with_source(
            target,
            props,
            limits,
            Some(&self.edit),
            self.items
                .first()
                .is_some_and(|item| !matches!(item.plan.action, Action::Prefix(..))),
        )
    }

    pub(crate) fn remove_plan(
        &self,
        target: &TargetArg<'_>,
        limits: &SemanticLimits,
    ) -> Result<Option<Plan>> {
        let mut plan = self
            .base
            .remove_plan_with_source(target, limits, Some(&self.edit))?;
        if let Some(plan) = &mut plan
            && !plan.target.present
            && self.inserted.get(&plan.key()) == Some(&true)
        {
            plan.target.present = true;
            plan.action = Action::Remove;
            plan.changed = true;
        }
        Ok(plan)
    }

    pub(crate) fn first_index(&self) -> Option<usize> {
        self.items.first().map(|item| item.index)
    }

    fn repeat_needs_barrier(&self, plan: &Plan) -> bool {
        if let Action::Prefix(cells, _) = &plan.action {
            return cells
                .iter()
                .any(|cell| self.inserted.contains_key(&cell.identity()));
        }
        // Removing an insertion in the same native edit also cancels
        // its ROW and any newly allocated string.
        self.inserted.get(&plan.key()).is_some_and(|inserted| {
            !((self.allow_repeated && plan.original.is_present())
                || (*inserted && matches!(plan.action, Action::Remove)))
        })
    }

    pub(crate) fn requires_barrier(&self, plan: &Plan, limits: &SemanticLimits) -> bool {
        self.items
            .first()
            .is_some_and(|first| match (&first.plan.action, &plan.action) {
                (Action::Column(_), Action::Column(_)) => {
                    first.plan.target.sheet != plan.target.sheet
                },
                (Action::Merge(_, a), Action::Merge(_, b))
                | (Action::Prefix(_, a), Action::Prefix(_, b)) => {
                    a != b || first.plan.target.sheet != plan.target.sheet
                },
                (Action::NewRow(_), Action::NewRow(_)) => false,
                (
                    Action::Merge(..) | Action::Column(_) | Action::Prefix(..) | Action::NewRow(_),
                    _,
                )
                | (
                    _,
                    Action::Merge(..) | Action::Column(_) | Action::Prefix(..) | Action::NewRow(_),
                ) => true,
                _ => false,
            })
            || self.repeat_needs_barrier(plan)
            || self
                .staged_bytes
                .checked_add(plan.charge())
                .is_none_or(|bytes| bytes > limits.max_staged_bytes())
            || (!self.items.is_empty()
                && self.patch_bytes.saturating_add(plan.patch_bytes) > payload::MAX_RUN_BYTES)
    }

    pub(crate) fn stage(&mut self, mut plan: Plan, index: usize) -> Result<bool> {
        if self.repeat_needs_barrier(&plan)
            || self
                .staged_bytes
                .checked_add(plan.charge())
                .is_none_or(|bytes| bytes > self.max_staged_bytes)
        {
            return Err(Error::new(
                Code::InternalError,
                "XLS cell coalescing barrier was not flushed",
            )
            .with_format(FileFormat::Xls));
        }
        let staged = self
            .staged_bytes
            .saturating_add(plan.charge())
            .saturating_add(size_of::<NativeValue>());
        let observed = self
            .base
            .retained_source_len()
            .saturating_mul(2)
            .saturating_add(size_of::<litchi_xls::Patch>())
            .saturating_add(size_of::<litchi_xls::package::edit::Edit>())
            .saturating_add(staged)
            .saturating_add(size_of::<Item>());
        if observed > self.max_snapshot_bytes {
            return Err(snapshot_limit(observed, self.max_snapshot_bytes));
        }
        // Staging reads no source: the run checks it when it opens and
        // around its commit.
        self.items
            .try_reserve(1)
            .map_err(|source| TransactionError::Allocation { source })?;
        self.inserted
            .try_reserve(1)
            .map_err(|source| TransactionError::Allocation { source })?;
        match &plan.action {
            Action::NewRow(row) => {
                plan.changed = row.apply_row(
                    &mut self.edit,
                    plan.target.sheet,
                    plan.target.reference.row(),
                )?
            },
            Action::Set(value) => {
                let selector = Selector::Position(Position::new(plan.target.sheet));
                if plan.target.present {
                    self.edit
                        .set_value(selector, plan.target.reference, value.clone())
                        .map_err(native_edit_error)?;
                } else {
                    self.edit
                        .insert_cell(selector, plan.target.reference, value.clone())
                        .map_err(native_edit_error)?;
                }
            },
            Action::Clear => {
                if plan.target.present {
                    self.edit
                        .set_value(
                            Selector::Position(Position::new(plan.target.sheet)),
                            plan.target.reference,
                            NativeValue::Blank,
                        )
                        .map_err(native_edit_error)?;
                }
            },
            Action::Remove => {
                self.edit
                    .remove_cell(
                        Selector::Position(Position::new(plan.target.sheet)),
                        plan.target.reference,
                    )
                    .map_err(native_edit_error)?;
            },
            Action::Prefix(cells, _) => {
                self.inserted
                    .try_reserve(cells.len())
                    .map_err(|source| TransactionError::Allocation { source })?;
                for cell in cells {
                    self.inserted.insert(cell.identity(), false);
                }
            },
            Action::Column(_) | Action::Merge(..) | Action::Noop => {},
        }
        self.inserted.insert(
            plan.key(),
            !plan.target.present && matches!(plan.action, Action::Set(_)),
        );
        self.staged_bytes = self.staged_bytes.saturating_add(plan.charge());
        self.patch_bytes = self.patch_bytes.saturating_add(plan.patch_bytes);
        let changed = plan.changed;
        self.items.push(Item { plan, index });
        Ok(changed)
    }

    pub(crate) fn commit(self) -> Result<(Xls, super::WriteCommit)> {
        let Self {
            base,
            source,
            edit,
            items,
            limits,
            max_snapshot_bytes,
            allow_repeated,
            ..
        } = self;
        let snapshot_limits = limits.with_snapshot_budget(max_snapshot_bytes);
        if let Some(first) = items.first()
            && matches!(
                first.plan.action,
                Action::Merge(..) | Action::Prefix(..) | Action::Column(_)
            )
        {
            let apply = |n| appearance::apply(&base, &items[..n], &snapshot_limits);
            let mut commit = apply(items.len()).map_err(|error| {
                // A conflicting addition stays invalid in every longer prefix.
                let mut low = 0;
                let mut high = items.len();
                while low + 1 < high {
                    let mid = (low + high) / 2;
                    if apply(mid).is_ok() {
                        low = mid;
                    } else {
                        high = mid;
                    }
                }
                error.with_item(items[low].index)
            })?;
            commit.operations = items.len();
            return Ok((base, commit));
        }
        let logical_noop = if allow_repeated {
            logical_noop(&items)
        } else {
            false
        };
        let original = if logical_noop {
            Some(base.original_package_for_noop()?)
        } else {
            None
        };
        base.check_source_for_write()?;
        let result = edit
            .commit()
            .map_err(native_edit_error)
            .and_then(|native| finish_commit(&base, native, items.len(), &snapshot_limits))
            .and_then(|commit| {
                if logical_noop {
                    let staged_snapshot_bytes = commit.snapshot_bytes;
                    let original = original
                        .as_ref()
                        .ok_or_else(|| Error::signed(FileFormat::Xls))?;
                    let empty = original
                        .edit()
                        .map_err(native_edit_error)?
                        .commit()
                        .map_err(native_edit_error)?;
                    let mut commit = finish_commit(&base, empty, items.len(), &snapshot_limits)?;
                    commit.operations = items.len();
                    commit.snapshot_bytes = commit.snapshot_bytes.max(staged_snapshot_bytes);
                    Ok(commit)
                } else {
                    Ok(commit)
                }
            });
        let freshness = base.check_source_for_write();
        match freshness.and(result) {
            Ok(commit) => Ok((base, commit)),
            Err(error) => Err(locate_failure(&base, &source, &items, error)),
        }
    }
}

fn logical_noop(items: &[Item]) -> bool {
    let mut final_values = HashMap::<CellIdentity, CellProofState>::new();
    let mut originals = HashMap::<CellIdentity, CellProofState>::new();
    for item in items {
        let plan = &item.plan;
        let key = plan.key();
        let original = originals
            .entry(key)
            .or_insert_with(|| plan.original.clone());
        let state = final_values.entry(key).or_insert_with(|| original.clone());
        match &plan.action {
            Action::NewRow(_) | Action::Column(_) | Action::Prefix(..) | Action::Merge(..) => {
                return false;
            },
            Action::Set(value) => *state = CellProofState::Present(value.clone()),
            Action::Clear if plan.target.present => {
                *state = CellProofState::Present(NativeValue::Blank);
            },
            Action::Remove if plan.target.present => *state = CellProofState::Absent,
            Action::Clear | Action::Remove | Action::Noop => {},
        }
    }
    !final_values.is_empty()
        && final_values
            .into_iter()
            .all(|(key, value)| value.is_comparable() && originals.get(&key) == Some(&value))
}

fn apply_item(edit: &mut litchi_xls::package::edit::Edit, item: &Item) -> Result<()> {
    match &item.plan.action {
        Action::NewRow(row) => {
            row.apply_row(
                edit,
                item.plan.target.sheet,
                item.plan.target.reference.row(),
            )?;
        },
        Action::Set(value) => {
            let selector = Selector::Position(Position::new(item.plan.target.sheet));
            if item.plan.target.present {
                edit.set_value(selector, item.plan.target.reference, value.clone())
                    .map_err(native_edit_error)?;
            } else {
                edit.insert_cell(selector, item.plan.target.reference, value.clone())
                    .map_err(native_edit_error)?;
            }
        },
        Action::Clear if item.plan.target.present => edit
            .set_value(
                Selector::Position(Position::new(item.plan.target.sheet)),
                item.plan.target.reference,
                NativeValue::Blank,
            )
            .map_err(native_edit_error)?,
        Action::Remove if item.plan.target.present => edit
            .remove_cell(
                Selector::Position(Position::new(item.plan.target.sheet)),
                item.plan.target.reference,
            )
            .map_err(native_edit_error)?,
        Action::Clear
        | Action::Remove
        | Action::Column(_)
        | Action::Prefix(..)
        | Action::Merge(..)
        | Action::Noop => {},
    }
    Ok(())
}

fn replay(base: &Xls, source: &Package, items: &[Item]) -> Result<Package> {
    base.check_source_for_write()?;
    let mut edit = source.edit().map_err(native_edit_error)?;
    for item in items {
        apply_item(&mut edit, item).map_err(|error| error.with_item(item.index))?;
    }
    let package = edit.commit().map_err(native_edit_error)?.into_package();
    base.check_source_for_write()?;
    Ok(package)
}

fn locate_failure(base: &Xls, source: &Package, items: &[Item], error: Error) -> Error {
    let Some(first) = items.first() else {
        return error;
    };
    if items.len() == 1
        || matches!(
            error.code(),
            Code::IoError
                | Code::Cancelled
                | Code::LimitExceeded
                | Code::InternalError
                | Code::DocumentProtected
        )
    {
        return error.with_item(first.index);
    }
    let middle = items.len() / 2;
    let prefix = match replay(base, source, &items[..middle]) {
        Ok(package) => package,
        Err(error) => return locate_failure(base, source, &items[..middle], error),
    };
    match replay(base, &prefix, &items[middle..]) {
        Err(error) => locate_failure(base, &prefix, &items[middle..], error),
        Ok(_) => error.with_item(first.index),
    }
}

fn operation_limit(observed: usize, maximum: usize) -> Error {
    Error::from(TransactionError::Limit {
        kind: crate::transaction::LimitKind::Operations,
        observed,
        maximum,
    })
    .with_format(FileFormat::Xls)
}

fn direct_target(
    file: &Xls,
    target: &TargetArg<'_>,
    limits: &SemanticLimits,
    source: Option<&litchi_xls::Edit>,
) -> Result<Option<(CellTarget, Option<NativeValue>)>> {
    let Some(path) = target.path() else {
        return Ok(None);
    };
    let Some(step) = path.path().steps().last() else {
        return Ok(None);
    };
    if step.cell_ref().is_none() {
        return Ok(None);
    }
    if limits.max_expanded_targets() == 0 {
        return Err(super::expanded_limit(1, limits.max_expanded_targets()));
    }
    let nav = if source.is_some() {
        super::Nav::coordinates(file)
    } else {
        super::Nav::new(file)
    };
    let node = crate::path::resolve::get(&nav, path)?;
    if node.element() != Kind::Cell {
        return Ok(None);
    }
    let Some((column, row)) = node.cell() else {
        return Err(
            Error::new(Code::InvalidPath, "the XLS cell reference is invalid")
                .with_format(FileFormat::Xls),
        );
    };
    let reference = Reference::new(row, column).map_err(native_value_error)?;
    let (present, formula, current) = if let Some(source) = source {
        let cell = source
            .source_cell(
                Selector::Position(Position::new(node.sheet_position())),
                reference,
            )
            .map_err(native_edit_error)?;
        (
            cell.is_some(),
            cell.is_some_and(|cell| cell.storage() == litchi_xls::cell_values::Storage::Formula),
            cell.map(|cell| cell.value().clone()),
        )
    } else {
        let state = node.cell_state()?;
        let (present, formula) = cell_state_facts(state);
        let current = match state {
            super::CellState::Stored(cell) => native_value(cell.value),
            super::CellState::Missing | super::CellState::Stub => None,
        };
        (present, formula, current)
    };
    // Inside a run the leaf `source_cell` read above checked the source.
    if source.is_none() {
        file.check_source()?;
    }
    Ok(Some((
        CellTarget {
            sheet: node.sheet_position(),
            reference,
            present,
            formula,
        },
        current,
    )))
}

fn native_value(value: &CellValue) -> Option<NativeValue> {
    match value {
        CellValue::Empty => Some(NativeValue::Blank),
        CellValue::Bool(value) => Some(NativeValue::Boolean(*value)),
        CellValue::Int(value) => Some(NativeValue::Number(*value as f64)),
        CellValue::Float(value) | CellValue::DateTime(value) => Some(NativeValue::Number(*value)),
        CellValue::String(value) => Some(NativeValue::Text(value.clone())),
        CellValue::Error(_) | CellValue::Formula { .. } => None,
    }
}
