use super::{
    CellTarget, Commit, FileFormat, NativeCellEdit, NativeScalar, NativeSelector, Result,
    SemanticLimits, TargetArg, WRITE_ENTRY_OVERHEAD, Xlsb, admit_cell_properties,
    check_cell_limits, check_remove_limits, native_error, package_from_editor,
    resolve_cell_targets,
};
use crate::error::{Code, Error};
use crate::props::Props;
use crate::transaction::Error as TransactionError;
use litchi_core::sheet::Cell as _;
use litchi_xlsb::cell_values::{EditOptions as NativeCellOptions, TransferLimits};
use std::collections::HashSet;

#[derive(Debug, Clone)]
pub(crate) enum Action {
    Set(NativeScalar),
    Remove,
}

#[derive(Debug, Clone)]
pub(crate) struct Plan {
    pub(crate) target: CellTarget,
    action: Action,
    staged_bytes: usize,
    original: Option<NativeScalar>,
    original_known: bool,
    present: bool,
}

impl Plan {
    fn key(&self) -> CellTarget {
        self.target
    }

    fn charge(&self) -> usize {
        self.staged_bytes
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
            if !super::direct_cell_path(target) {
                return Ok(None);
            }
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
            let assignments = admit_cell_properties(props, limits)?;
            if assignments.formula.is_some() || !assignments.format.is_empty() {
                // Formulas and formats are staged by the ordinary cell
                // route; the payload run carries scalar values only.
                return Ok(None);
            }
            let Some(value) = assignments.value.as_ref().cloned() else {
                // Empty property sets retain XLSX's admitted no-op
                // behavior, but do not enter a payload run.
                return Ok(None);
            };
            check_cell_limits(1, &assignments, limits)?;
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
                action: Action::Set(value),
                staged_bytes: assignments.staged_bytes,
                original,
                original_known,
                present,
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
        let edit = source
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
            })?;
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

    pub(crate) fn first_index(&self) -> Option<usize> {
        self.items.first().map(|item| item.index)
    }

    pub(crate) fn requires_barrier(&self, plan: &Plan, limits: &SemanticLimits) -> bool {
        plan.target.sheet != self.sheet
            || (self.seen.contains(&plan.key()) && !(self.allow_repeated && plan.present))
            || self
                .staged_bytes
                .checked_add(plan.charge())
                .is_none_or(|bytes| bytes > limits.max_staged_bytes())
    }

    pub(crate) fn stage(&mut self, plan: Plan, index: usize) -> Result<bool> {
        if plan.target.sheet != self.sheet
            || (self.seen.contains(&plan.key()) && !(self.allow_repeated && plan.present))
            || self
                .staged_bytes
                .checked_add(plan.charge())
                .is_none_or(|bytes| bytes > self.max_staged_bytes)
        {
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
            .try_reserve(1)
            .map_err(|source| TransactionError::Allocation { source })?;
        let changed = match &plan.action {
            Action::Set(value) => self
                .edit
                .set_scalar(plan.target.reference, value.clone())
                .map_err(native_error)?,
            Action::Remove => self
                .edit
                .remove(plan.target.reference)
                .map_err(native_error)?,
        };
        self.seen.insert(plan.key());
        self.staged_bytes = self.staged_bytes.saturating_add(plan.charge());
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
            ..
        } = self;
        let authored_operations = items.len();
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
                    canonical.snapshot_bytes =
                        canonical.snapshot_bytes.max(staged_snapshot_bytes);
                    Ok(canonical)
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
            Action::Set(value) => Some(value.clone()),
            Action::Remove if plan.present => None,
            Action::Remove => plan.original.clone(),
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
            litchi_core::sheet::CellValue::Int(value) => {
                Some(NativeScalar::Number(*value as f64))
            },
            litchi_core::sheet::CellValue::Float(value)
            | litchi_core::sheet::CellValue::DateTime(value) => {
                Some(NativeScalar::Number(*value))
            },
            litchi_core::sheet::CellValue::String(value) => {
                Some(NativeScalar::Text(value.clone()))
            },
            litchi_core::sheet::CellValue::Error(_)
            | litchi_core::sheet::CellValue::Formula { .. } => return Ok((true, false, None)),
        },
    };
    Ok((true, true, value))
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
    let mut edit = source
        .edit_cell_values_with_options(
            NativeSelector::from(first.plan.target.sheet),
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
        })?;
    for item in items {
        let result = match &item.plan.action {
            Action::Set(value) => edit.set_scalar(item.plan.target.reference, value.clone()),
            Action::Remove => edit.remove(item.plan.target.reference),
        };
        result.map_err(|error| native_error(error).with_item(item.index))?;
    }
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
