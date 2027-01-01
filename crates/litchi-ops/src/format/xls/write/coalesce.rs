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

mod features;
mod inputs;
mod split;

pub(crate) use split::Parts;

#[derive(Debug, Clone)]
enum Action {
    Set(NativeValue),
    Rich(super::super::runs::Runs),
    NewRow(layout::LayoutAssignments),
    Merge(Vec<Area>, bool),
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

impl Action {
    /// Whether the worksheet-feature editor applies this change. A run of
    /// them is one native edit, whatever sheets and kinds it mixes.
    const fn is_feature(&self) -> bool {
        matches!(self, Self::Column(_) | Self::Prefix(..) | Self::Merge(..))
    }
}

impl Plan {
    pub(crate) fn unchanged_format(&self) -> bool {
        !self.changed && self.action.is_feature()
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
    features: features::Staged,
    staged_bytes: usize,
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
            if super::groups::requested(props) {
                return Ok(None);
            }
            if let Some(plan) = features::plan(self, path, props, limits, preflush)? {
                return Ok(Some(plan));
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
            let admitted = if props.iter().any(|(k, _)| k.eq_ignore_ascii_case("type")) {
                let (plan, format) = super::typed::prepare(self, props, limits)?;
                // Dates can supply an implicit number format, which needs the XF edit.
                if format.is_some() {
                    return Ok(None);
                }
                plan
            } else {
                if props.cell_decimal().is_some()
                    || props
                        .iter()
                        .any(|(k, _)| k.eq_ignore_ascii_case("numberformat"))
                {
                    return Ok(None);
                }
                match admit_cell_property(props, limits) {
                    // The individual handler can identify a partial array
                    // or what-if edit and name its content property.
                    Err(e) if props.len() > 1 && e.code() == Code::InvalidArgument => {
                        return Ok(None);
                    },
                    result => result?,
                }
            };
            // Formula writes keep the ordinary handler: each one is a
            // removal and an authored Formula, not a scalar staging.
            if matches!(
                admitted.assignment,
                CellAssignment::Noop
                    | CellAssignment::Retype(_)
                    | CellAssignment::Formula(_)
                    | CellAssignment::Format(_)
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
                CellAssignment::Runs(runs) if target.present || signed || runs.format.is_some() => {
                    return Ok(None);
                },
                CellAssignment::Runs(runs) => {
                    // A color absent from this workbook must reach the
                    // individual handler for warning-mode retries.
                    if runs.spans.iter().any(|(_, font)| font.color.is_some()) {
                        let palette = super::super::node::styles(self)?.palette;
                        if runs
                            .spans
                            .iter()
                            .filter_map(|(_, f)| f.color)
                            .any(|c| !palette.palette_colors().contains(&c))
                        {
                            return Ok(None);
                        }
                    }
                    true
                },
                CellAssignment::Value(value) => !target.present || current.as_ref() != Some(value),
                CellAssignment::Clear => {
                    target.present && current.as_ref() != Some(&NativeValue::Blank)
                },
                CellAssignment::Retype(_)
                | CellAssignment::Formula(_)
                | CellAssignment::Format(_)
                | CellAssignment::Noop => false,
            };
            let action = match admitted.assignment {
                CellAssignment::Value(value) => Action::Set(value),
                CellAssignment::Runs(runs) => Action::Rich(runs),
                CellAssignment::Clear => Action::Clear,
                CellAssignment::Retype(_)
                | CellAssignment::Formula(_)
                | CellAssignment::Format(_)
                | CellAssignment::Noop => {
                    return Ok(None);
                },
            };
            Ok(Some(Plan {
                target,
                action,
                staged_bytes: admitted.staged_bytes,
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
            features: features::Staged::default(),
            staged_bytes: 0,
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
                .is_some_and(|item| !item.plan.action.is_feature()),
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
        if plan.action.is_feature() {
            return self.features.conflicts(plan);
        }
        // Removing an insertion in the same native edit also cancels
        // its ROW and any newly allocated string.
        self.inserted.get(&plan.key()).is_some_and(|inserted| {
            !((self.allow_repeated && plan.original.is_present())
                || (*inserted && matches!(plan.action, Action::Remove)))
        })
    }

    pub(crate) fn requires_barrier(&self, plan: &Plan, limits: &SemanticLimits) -> bool {
        self.items.first().is_some_and(|first| {
            let (first, next) = (&first.plan.action, &plan.action);
            first.is_feature() != next.is_feature()
                || matches!(first, Action::NewRow(_)) != matches!(next, Action::NewRow(_))
        }) || self.repeat_needs_barrier(plan)
            || self
                .staged_bytes
                .checked_add(plan.charge())
                .is_none_or(|bytes| bytes > limits.max_staged_bytes())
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
            Action::Rich(_) => self
                .edit
                .insert_cell(
                    plan.target.sheet,
                    plan.target.reference,
                    NativeValue::Text(String::new()),
                )
                .map_err(native_edit_error)?,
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
            Action::Column(_) | Action::Prefix(..) | Action::Merge(..) => {
                self.features.stage(&plan)?;
            },
            Action::Noop => {},
        }
        self.inserted.insert(
            plan.key(),
            !plan.target.present && matches!(plan.action, Action::Set(_)),
        );
        self.staged_bytes = self.staged_bytes.saturating_add(plan.charge());
        let changed = plan.changed;
        self.items.push(Item { plan, index });
        Ok(changed)
    }

    /// The commit of the run, or of its first part and what continues it when
    /// the patch is too large for one native edit.
    pub(crate) fn commit(self) -> Result<(Xls, super::WriteCommit, Option<Parts>)> {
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
            && first.plan.action.is_feature()
        {
            let apply = |n| features::apply(&base, &items[..n], &snapshot_limits);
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
            return Ok((base, commit, None));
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
        let native = edit.commit();
        // A signed run stays whole: only all of its changes together prove
        // that it restores the signed bytes.
        if let Err(error) = &native
            && !allow_repeated
            && items.len() > 1
            && let Some(capacity) = split::exceeded(error)
        {
            drop(source);
            let mut parts = Parts::new(base.clone(), items, limits, max_snapshot_bytes, capacity);
            let Some((_, first)) = parts.next()? else {
                return Err(
                    Error::new(Code::InternalError, "a divided XLS run is empty")
                        .with_format(FileFormat::Xls),
                );
            };
            return Ok((base, first, Some(parts)));
        }
        let result = native
            .map_err(native_edit_error)
            .and_then(|native| publish_values(&base, native, &items, &snapshot_limits))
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
            Ok(commit) => Ok((base, commit, None)),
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
            Action::Rich(_)
            | Action::NewRow(_)
            | Action::Column(_)
            | Action::Prefix(..)
            | Action::Merge(..) => {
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
        Action::Rich(_) => edit
            .insert_cell(
                item.plan.target.sheet,
                item.plan.target.reference,
                NativeValue::Text(String::new()),
            )
            .map_err(native_edit_error)?,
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

// The scalar edit makes all missing LabelSst records together. Install
// their text and fonts before publishing the single reversible patch.
fn publish_values(
    base: &Xls,
    native: litchi_xls::Commit,
    items: &[Item],
    limits: &SemanticLimits,
) -> Result<super::WriteCommit> {
    let mut cells = Vec::new();
    let mut key = "runs";
    for item in items {
        if let Action::Rich(runs) = &item.plan.action {
            key = &runs.key;
            cells.push(litchi_xls::sheet_features::edit::RichCell {
                sheet: item.plan.target.sheet,
                cell: item.plan.target.reference,
                runs: &runs.spans,
            });
        }
    }
    if cells.is_empty() {
        return finish_commit(base, native, items.len(), limits);
    }
    let mut result = super::super::runs::publish(base, native, &cells, None, key, limits)?;
    result.operations = items.len();
    Ok(result)
}

fn replay(base: &Xls, source: &Package, items: &[Item]) -> Result<Package> {
    base.check_source_for_write()?;
    let mut edit = source.edit().map_err(native_edit_error)?;
    for item in items {
        apply_item(&mut edit, item).map_err(|error| error.with_item(item.index))?;
    }
    let native = edit.commit().map_err(native_edit_error)?;
    let package = if items
        .iter()
        .any(|i| matches!(i.plan.action, Action::Rich(_)))
    {
        publish_values(base, native, items, &SemanticLimits::default())?
            .after
            .editable_package()?
    } else {
        native.into_package()
    };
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
    // Coordinate-only resolution skips the source scan that records
    // table presence. On the first input in another tab, give that scan
    // a chance to rule out tables before loading the whole workbook.
    if source.is_some()
        && file.0.table_rows.get().is_none()
        && let Some(book) = file.owner().source_workbook()
        && book.may_have_tables(node.sheet_position())
        && let Some(sheet) = super::super::owner::SheetHandle::at(file, node.sheet_position())?
    {
        // Failure leaves the table lookup below on its full reader path.
        let _ = sheet.cell((row, column));
    }
    // Header changes also write the ListObject. Resolve them against
    // the previous command's published captions, including duplicates.
    if file.table_cell(node.sheet_position(), reference)?.is_some() {
        return Ok(None);
    }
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
    // A scalar replaces the formula even when it matches its cached
    // result. Array and table members still need the individual handler
    // to check the selection and identify the offending property.
    let current = if formula {
        if file.signature() == crate::format::signature::Signature::Signed {
            return Ok(None);
        }
        let Some(sheet) = super::super::owner::SheetHandle::at(file, node.sheet_position())? else {
            return Ok(None);
        };
        let Some(cell) = sheet.eager_worksheet()?.get_cell(row, column) else {
            return Ok(None);
        };
        if cell.is_array_formula() || matches!(cell.formula_bytes(), Some([2, ..])) {
            return Ok(None);
        }
        None
    } else {
        current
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
