//! Each run shares a single native worksheet edit and history snapshot.
//! Flush between values and formats so a style sees the newly written cell.
//! Overlapping formats also need a fresh view of the preceding edit.

use super::super::feature_write::table::headers::{Headers, Renamed};
use super::{
    CellTarget, Commit, FileFormat, NativeCellEdit, NativeScalar, NativeSelector, Result,
    SemanticLimits, TargetArg, WRITE_ENTRY_OVERHEAD, Xlsb, cell_assignments, check_cell_limits,
    check_remove_limits, native_error, package_from_editor, resolve_cell_targets,
};
use crate::error::{Code, Error};
use crate::props::Props;
use crate::transaction::Error as TransactionError;
use litchi_core::sheet::Cell as _;
use litchi_xlsb::cell_values::{EditOptions as NativeCellOptions, TransferLimits};
use std::borrow::Cow;
use std::collections::HashSet;

#[derive(Debug, Clone)]
pub(crate) enum Action {
    Set(NativeScalar, Option<super::DateFormat>),
    Formula(String),
    Remove,
    Format {
        targets: Vec<CellTarget>,
        format: Box<super::NativeFormat>,
    },
}

#[derive(Debug, Clone)]
pub(crate) struct Plan {
    pub(crate) target: CellTarget,
    action: Action,
    staged_bytes: usize,
    original: Option<NativeScalar>,
    original_known: bool,
    present: bool,
    /// The value key as the caller spelled it; a removal has none.
    key: Option<Cow<'static, str>>,
}

impl Plan {
    fn key(&self) -> CellTarget {
        self.target
    }

    fn is_format(&self) -> bool {
        matches!(self.action, Action::Format { .. })
    }

    fn targets(&self) -> &[CellTarget] {
        match &self.action {
            Action::Format { targets, .. } => targets,
            _ => std::slice::from_ref(&self.target),
        }
    }

    fn apply(&self, edit: &mut NativeCellEdit, source: &litchi_xlsb::Package) -> Result<bool> {
        match &self.action {
            Action::Set(value, date) => {
                let at = self.target.reference;
                let code = match date {
                    Some(kind) => super::date::resolve(source, edit, at, *kind)?.apply,
                    None => None,
                };
                let mut changed = edit.set_scalar(at, value.clone()).map_err(|error| {
                    super::cell::assignment_error(error, self.key.as_deref().unwrap_or("value"))
                })?;
                if let Some(code) = code {
                    let mut format = super::NativeFormat::default();
                    format.number_format = Some(code.to_owned());
                    changed |= edit.set_format(at, &format).map_err(native_error)?;
                }
                Ok(changed)
            },
            Action::Formula(text) => {
                edit.set_formula_text(self.target.reference, text)
                    .map_err(|e| {
                        super::cell::assignment_error(e, self.key.as_deref().unwrap_or("formula"))
                    })
            },
            Action::Remove => edit.remove(self.target.reference).map_err(native_error),
            Action::Format { targets, format } => {
                let mut changed = false;
                for target in targets {
                    changed |= edit
                        .set_format(target.reference, format)
                        .map_err(|error| super::cell::format_error(error, format))?;
                }
                Ok(changed)
            },
        }
    }
}

struct Item {
    plan: Plan,
    index: usize,
}

pub(crate) struct Run {
    base: Xlsb,
    source: litchi_xlsb::Package,
    edit: NativeCellEdit,
    sheet: usize,
    items: Vec<Item>,
    seen: HashSet<CellTarget>,
    staged_bytes: usize,
    native_limits: TransferLimits,
    snapshot_budget: usize,
    max_staged_bytes: usize,
    allow_repeated: bool,
    /// The tables of the sheet, looked up at the first value.
    headers: Option<Option<Headers>>,
}

impl Xlsb {
    pub(crate) fn cell_plan(
        &self,
        target: &TargetArg<'_>,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<Option<Plan>> {
        self.check_source_for_replay()?;
        let result = (|| {
            let range = if super::direct_cell_path(target) {
                None
            } else if let Some(range) = target
                .path()
                .and_then(|path| path.path().steps().get(1..)?.last()?.cell_range())
            {
                Some(range)
            } else {
                return Ok(None);
            };
            // A hyperlink or merge uses its own worksheet transaction, including
            // when a scalar assignment accompanies it. Flush the scalar run first.
            if props.iter().any(|(key, _)| {
                super::super::feature_write::cell_link_key(key.as_str()).is_some()
                    || super::super::spec::MERGE_WRITE_TABLE
                        .lookup(key.as_str())
                        .is_some()
            }) {
                return Ok(None);
            }
            let assignments = cell_assignments(self, props, limits)
                .map_err(|error| super::content::spelled(error, props))?;
            if ((assignments.formula.is_some() || assignments.date.is_some())
                && self.signature() == crate::format::signature::Signature::Signed)
                || assignments
                    .formula
                    .as_deref()
                    .and_then(super::cell::table_arguments)
                    .is_some()
                || assignments.retype.is_some()
                || props.cell_decimal().is_some()
            {
                return Ok(None);
            }
            if !assignments.format.is_empty() {
                // Mixed writes and the signed-package cancellation proof use
                // the ordinary cell route.
                if assignments.value.is_some()
                    || assignments.formula.is_some()
                    || self.signature() == crate::format::signature::Signature::Signed
                {
                    return Ok(None);
                }
                check_cell_limits(range.map_or(1, super::range_area), &assignments, limits)?;
                let Some(targets) = resolve_cell_targets(self, target, limits)? else {
                    return Ok(None);
                };
                check_cell_limits(targets.len(), &assignments, limits)?;
                return Ok(Some(Plan {
                    target: targets[0],
                    staged_bytes: assignments.staged_bytes * targets.len(),
                    action: Action::Format {
                        targets,
                        format: Box::new(assignments.format),
                    },
                    original: None,
                    original_known: false,
                    present: false,
                    key: None,
                }));
            }
            if range.is_some() {
                return Ok(None);
            }
            check_cell_limits(1, &assignments, limits)?;
            let action = if let Some(text) = assignments.formula {
                Action::Formula(text)
            } else if let Some(value) = assignments.value {
                Action::Set(value, assignments.date)
            } else {
                return Ok(None);
            };
            let Some(targets) = resolve_cell_targets(self, target, limits)? else {
                return Ok(None);
            };
            if targets.len() != 1 {
                return Ok(None);
            }
            let spelling = target;
            let target = targets[0];
            let signed = self.signature() == crate::format::signature::Signature::Signed;
            let (present, original_known, original) = if signed {
                original_scalar(self, spelling)?
            } else {
                (false, true, None)
            };
            Ok(Some(Plan {
                target,
                action,
                staged_bytes: assignments.staged_bytes,
                original,
                original_known,
                present,
                key: super::cell::value_key(props).map(|key| match key {
                    "value" => Cow::Borrowed("value"),
                    key => Cow::Owned(key.to_owned()),
                }),
            }))
        })();
        self.check_source_for_replay().and(result)
    }

    pub(crate) fn remove_plan(
        &self,
        target: &TargetArg<'_>,
        limits: &SemanticLimits,
    ) -> Result<Option<Plan>> {
        self.check_source_for_replay()?;
        let result = (|| {
            if !super::direct_cell_path(target) {
                return Ok(None);
            }
            let Some(targets) = resolve_cell_targets(self, target, limits)? else {
                return Ok(None);
            };
            if targets.len() != 1 {
                return Ok(None);
            }
            check_remove_limits(1, limits)?;
            let spelling = target;
            let target = targets[0];
            let signed = self.signature() == crate::format::signature::Signature::Signed;
            let (present, original_known, original) = if signed {
                original_scalar(self, spelling)?
            } else {
                (false, true, None)
            };
            Ok(Some(Plan {
                target,
                action: Action::Remove,
                staged_bytes: WRITE_ENTRY_OVERHEAD,
                original,
                original_known,
                present,
                key: None,
            }))
        })();
        self.check_source_for_replay().and(result)
    }
}

impl Run {
    pub(crate) fn new(
        base: &Xlsb,
        sheet: usize,
        limits: &SemanticLimits,
        remaining_snapshot: usize,
    ) -> Result<Self> {
        if remaining_snapshot == 0 {
            return Err(super::snapshot_limit(
                limits.max_snapshot_bytes().saturating_add(1),
                limits.max_snapshot_bytes(),
            ));
        }
        base.check_source_for_replay()?;
        let source = package_from_editor(
            if base.signature() == crate::format::signature::Signature::Signed {
                base.editor_for_write()?
            } else {
                base.editor()?
            },
        );
        let native_budget = super::cell_snapshot_budget(remaining_snapshot)?;
        let native_limits = TransferLimits::new(
            native_budget,
            limits.max_expanded_targets(),
            1,
            native_budget,
        );
        let edit = open_edit(&source, sheet, native_limits)?;
        base.check_source_for_replay()?;
        Ok(Self {
            base: base.clone(),
            source,
            edit,
            sheet,
            items: Vec::new(),
            seen: HashSet::new(),
            staged_bytes: 0,
            native_limits,
            snapshot_budget: remaining_snapshot,
            max_staged_bytes: limits.max_staged_bytes(),
            allow_repeated: base.signature() == crate::format::signature::Signature::Signed,
            headers: None,
        })
    }

    pub(crate) fn cell_plan(
        &self,
        target: &TargetArg<'_>,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<Option<Plan>> {
        self.base.cell_plan(target, props, limits)
    }

    pub(crate) fn remove_plan(
        &self,
        target: &TargetArg<'_>,
        limits: &SemanticLimits,
    ) -> Result<Option<Plan>> {
        self.base.remove_plan(target, limits)
    }

    /// All reads can use the same published sheet only for one run of
    /// distinct scalar values without table renames or format changes.
    pub(crate) fn independent_values(&self, count: usize) -> bool {
        self.items.len() == count
            && self.seen.len() == count
            && self.items.iter().all(|item| {
                matches!(item.plan.action, Action::Set(_, None))
                    && !matches!(&self.headers, Some(Some(headers)) if headers.holds(item.plan.target.reference))
            })
    }

    pub(crate) fn first_index(&self) -> Option<usize> {
        self.items.first().map(|item| item.index)
    }

    pub(crate) fn requires_barrier(&self, plan: &Plan, limits: &SemanticLimits) -> bool {
        self.needs_flush(plan, limits.max_staged_bytes())
    }

    fn needs_flush(&self, plan: &Plan, max_staged_bytes: usize) -> bool {
        plan.target.sheet != self.sheet
            || (matches!(plan.action, Action::Set(..) | Action::Formula(_))
                && self.edit.is_removed(plan.target.reference))
            || self
                .items
                .first()
                .is_some_and(|item| item.plan.is_format() != plan.is_format())
            || (plan.is_format()
                && self.seen.len() + plan.targets().len() > self.native_limits.changes())
            || (!(self.allow_repeated && plan.present)
                && plan.targets().iter().any(|key| self.seen.contains(key)))
            || self
                .staged_bytes
                .checked_add(plan.staged_bytes)
                .is_none_or(|bytes| bytes > max_staged_bytes)
    }

    /// Turn a value for a table header into text and rename its column.
    fn rename(&mut self, plan: &mut Plan) -> Result<Option<Renamed>> {
        let mut blank = NativeScalar::Blank;
        let (value, date) = match &mut plan.action {
            Action::Set(value, date) => (Some(value), *date),
            Action::Formula(_) => (None, None),
            Action::Remove => (Some(&mut blank), None),
            Action::Format { .. } => return Ok(None),
        };
        let headers = match &mut self.headers {
            Some(headers) => headers,
            slot => slot.insert(Headers::read(&self.base, self.sheet)?),
        };
        let Some(headers) = headers else {
            return Ok(None);
        };
        let key = plan.key.as_deref();
        let at = plan.target.reference;
        let code = if let Some(kind) = date
            && headers.holds(at)
        {
            Some(super::date::resolve(&self.source, &mut self.edit, at, kind)?.display)
        } else {
            None
        };
        let old = headers.take(&self.base, at, value, code, key)?;
        if let Err(error) = headers.check(key) {
            old.map(|old| headers.rename(old));
            return Err(error);
        }
        Ok(old)
    }

    pub(crate) fn stage(&mut self, mut plan: Plan, index: usize) -> Result<bool> {
        if self.needs_flush(&plan, self.max_staged_bytes) {
            return Err(Error::new(
                Code::InternalError,
                "XLSB cell coalescing barrier was not flushed",
            )
            .with_format(FileFormat::Xlsb));
        }
        self.base.check_source_for_replay()?;
        self.items
            .try_reserve(1)
            .map_err(|source| TransactionError::Allocation { source })?;
        self.seen
            .try_reserve(plan.targets().len())
            .map_err(|source| TransactionError::Allocation { source })?;
        let renamed = self.rename(&mut plan)?;
        let changed = match plan.apply(&mut self.edit, &self.source) {
            Ok(changed) => changed,
            Err(error) => {
                if let (Some(old), Some(Some(headers))) = (renamed, &mut self.headers) {
                    headers.rename(old);
                }
                if plan.is_format() || matches!(plan.action, Action::Set(_, Some(_))) {
                    // A later cell can reject a format. Restore the accepted
                    // prefix before a warning policy can flush or retry it.
                    self.edit =
                        staged_edit(&self.source, self.sheet, self.native_limits, &self.items)?;
                }
                return Err(error);
            },
        };
        self.seen.extend(plan.targets());
        self.staged_bytes += plan.staged_bytes;
        self.items.push(Item { plan, index });
        self.base.check_source_for_replay()?;
        Ok(changed)
    }

    pub(crate) fn commit(self) -> Result<(Xlsb, Commit)> {
        let Self {
            base,
            source,
            edit,
            items,
            sheet,
            native_limits,
            snapshot_budget,
            allow_repeated,
            headers,
            ..
        } = self;
        let authored_operations = items.iter().map(|item| item.plan.targets().len()).sum();
        let logical_noop = allow_repeated && logical_noop(&items);
        let original = if logical_noop {
            Some(base.original_package_for_noop()?)
        } else {
            None
        };
        base.check_source_for_replay()?;
        let result = edit
            .commit()
            .map_err(native_error)
            .and_then(|native| {
                Commit::from_cell_native(
                    &base,
                    native,
                    sheet,
                    native_limits,
                    snapshot_budget,
                    authored_operations,
                )
            })
            .and_then(|commit| {
                if logical_noop {
                    let staged_snapshot_bytes = commit.snapshot_bytes;
                    drop(commit);
                    let original = original
                        .as_ref()
                        .ok_or_else(|| Error::signed(FileFormat::Xlsb))?;
                    let empty = original
                        .edit_cell_values_with_options(
                            NativeSelector::from(sheet),
                            NativeCellOptions::new().transfer_limits(native_limits),
                        )
                        .map_err(native_error)?
                        .resolve()
                        .map_err(native_error)?
                        .ok_or_else(|| {
                            Error::new(
                                Code::OutOfRange,
                                "the XLSB worksheet position is out of range",
                            )
                            .with_format(FileFormat::Xlsb)
                        })?
                        .commit()
                        .map_err(native_error)?;
                    let mut canonical = Commit::from_cell_native(
                        &base,
                        empty,
                        sheet,
                        native_limits,
                        snapshot_budget,
                        authored_operations,
                    )?;
                    // The native changed probe may retain more than the
                    // canonical signed identity patch.  Keep the peak
                    // staged charge when replacing it with that genuine
                    // empty patch, otherwise a signed cancellation would
                    // under-report its snapshot budget.
                    canonical.snapshot_bytes = canonical.snapshot_bytes.max(staged_snapshot_bytes);
                    Ok(canonical)
                } else if let Some(Some(headers)) = headers {
                    headers.finish(&base, commit, snapshot_budget)
                } else {
                    Ok(commit)
                }
            });
        let freshness = base.check_source_for_replay();
        match freshness.and(result) {
            Ok(mut commit) => {
                commit.operations = authored_operations;
                Ok((base, commit))
            },
            Err(error) => Err(locate_failure(
                &base,
                &source,
                items.as_slice(),
                native_limits,
                error,
            )),
        }
    }
}

fn logical_noop(items: &[Item]) -> bool {
    let mut final_values = std::collections::HashMap::<CellTarget, Option<NativeScalar>>::new();
    let mut originals =
        std::collections::HashMap::<CellTarget, (bool, Option<NativeScalar>)>::new();
    for item in items {
        let plan = &item.plan;
        originals
            .entry(plan.key())
            .or_insert((plan.original_known, plan.original.clone()));
        let final_value = match &plan.action {
            Action::Set(value, _) => Some(value.clone()),
            Action::Remove if plan.present => None,
            Action::Remove => plan.original.clone(),
            Action::Formula(_) | Action::Format { .. } => return false,
        };
        final_values.insert(plan.key(), final_value);
    }
    !final_values.is_empty()
        && final_values.into_iter().all(|(key, value)| {
            originals
                .get(&key)
                .is_some_and(|(known, original)| *known && original == &value)
        })
}

/// Read the original scalar without constructing a second public owner.
/// A missing cell is a known `None`; unsupported formula/error payloads are
/// unknown and therefore cannot prove a signed cancellation.
fn original_scalar(
    file: &Xlsb,
    spelling: &TargetArg<'_>,
) -> Result<(bool, bool, Option<NativeScalar>)> {
    let Some(path) = spelling.path() else {
        return Ok((false, false, None));
    };
    let node = crate::path::resolve::get(&super::super::Nav::new(file), path)?;
    let Some(state) = node.cell_state()? else {
        return Ok((false, false, None));
    };
    let value = match state {
        super::super::node::CellState::Missing | super::super::node::CellState::Covered(_) => {
            return Ok((false, true, None));
        },
        super::super::node::CellState::Stub => return Ok((false, false, None)),
        super::super::node::CellState::Stored(cell) => match cell.value() {
            litchi_core::sheet::CellValue::Empty => Some(NativeScalar::Blank),
            litchi_core::sheet::CellValue::Bool(value) => Some(NativeScalar::Boolean(*value)),
            litchi_core::sheet::CellValue::Int(value) => Some(NativeScalar::Number(*value as f64)),
            litchi_core::sheet::CellValue::Float(value)
            | litchi_core::sheet::CellValue::DateTime(value) => Some(NativeScalar::Number(*value)),
            litchi_core::sheet::CellValue::String(value) => Some(NativeScalar::Text(value.clone())),
            litchi_core::sheet::CellValue::Error(_)
            | litchi_core::sheet::CellValue::Formula { .. } => return Ok((true, false, None)),
        },
    };
    Ok((true, true, value))
}

fn open_edit(
    source: &litchi_xlsb::Package,
    sheet: usize,
    limits: TransferLimits,
) -> Result<NativeCellEdit> {
    source
        .edit_cell_values_with_options(
            NativeSelector::from(sheet),
            NativeCellOptions::new().transfer_limits(limits),
        )
        .map_err(native_error)?
        .resolve()
        .map_err(native_error)?
        .ok_or_else(|| {
            Error::new(
                Code::OutOfRange,
                "the XLSB worksheet position is out of range",
            )
            .with_format(FileFormat::Xlsb)
        })
}

fn staged_edit(
    source: &litchi_xlsb::Package,
    sheet: usize,
    limits: TransferLimits,
    items: &[Item],
) -> Result<NativeCellEdit> {
    let mut edit = open_edit(source, sheet, limits)?;
    for item in items {
        item.plan
            .apply(&mut edit, source)
            .map_err(|error| error.with_item(item.index))?;
    }
    Ok(edit)
}

fn replay(
    base: &Xlsb,
    source: &litchi_xlsb::Package,
    items: &[Item],
    limits: TransferLimits,
) -> Result<litchi_xlsb::Package> {
    base.check_source_for_replay()?;
    let Some(first) = items.first() else {
        return Ok(source.clone());
    };
    let edit = staged_edit(source, first.plan.target.sheet, limits, items)?;
    let package = edit.commit().map_err(native_error)?.into_package();
    base.check_source_for_replay()?;
    Ok(package)
}

fn locate_failure(
    base: &Xlsb,
    source: &litchi_xlsb::Package,
    items: &[Item],
    limits: TransferLimits,
    error: Error,
) -> Error {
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
    let prefix = match replay(base, source, &items[..middle], limits) {
        Ok(package) => package,
        Err(error) => return locate_failure(base, source, &items[..middle], limits, error),
    };
    match replay(base, &prefix, &items[middle..], limits) {
        Err(error) => locate_failure(base, &prefix, &items[middle..], limits, error),
        Ok(_) => error.with_item(first.index),
    }
}
