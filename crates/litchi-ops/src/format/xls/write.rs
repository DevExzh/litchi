//! Unified scalar XLS writes over the canonical native package transaction.
//!
//! The BIFF8 editor owns all publication and dependency checks.  This module
//! only admits the unified target/property shape, expands bounded selectors,
//! coerces the common scalar union, and publishes one native `Package::edit`
//! for the complete operation.

use std::collections::HashSet;
use std::mem::size_of;

use litchi_core::{FileFormat, Position};
use litchi_xls::cell_values::{Reference, Selector, Value as NativeValue};
use litchi_xls::sheet_features::edit::{CellAppearance, Edit as SheetEdit};

use super::node::{CellState, Item, Node};
use super::spec::{CELL_WRITE_TABLE, CellSetter, Kind};
use super::{Nav, Xls};
use crate::error::{Code, Error, Result};
use crate::props::{IntoProps, PropValue, Props};
use crate::registry::{Access, Operation};
use crate::target::TargetArg;
use crate::transaction::{Error as TransactionError, LimitKind, SemanticLimits};
use crate::value::Scalar;
mod sheet;
pub(crate) use sheet::dump_sheet_settings;
use sheet::{is_sheet_property, set_sheet_with_limits};

mod cell_add;
mod shift;
pub(super) mod table_cells;
mod typed;
pub(super) use cell_add::add_cell;
mod cell_format;
mod cells;
mod merges;
mod prefix;
pub(super) use cell_format::{border_palette_error, fill_palette_error, stage_format};
use cells::{admit_cell_property, set_cells_with_limits};

/// The patch an XLS write step retains: a primary edit, a metadata edit or
/// a worksheet-feature edit. Each exposes the exact package
/// images the generic history compares.
#[allow(
    clippy::large_enum_variant,
    reason = "the step history boxes the patch; the primary patch is the common one"
)]
pub(crate) enum StepPatch {
    /// A primary content edit.
    Primary(litchi_xls::Patch),
    /// Exact comparison for a group of inputs followed by more commands.
    Inputs(Box<[u8]>, Box<[u8]>),
    /// A tab visibility edit.
    Visibility(litchi_xls::sheet_visibility::Patch),
    /// A metadata edit.
    Metadata(litchi_xls::package::metadata::Patch),
    /// A worksheet-feature edit.
    Features(litchi_xls::sheet_features::edit::Patch),
    /// A worksheet filter, with the number of rows it could not judge.
    Filtered(litchi_xls::sheet_features::edit::Patch, usize),
    /// Two dependent native edits published as a single operation.
    Sequence(Box<(Self, Self)>),
}

impl StepPatch {
    pub(crate) fn before(&self) -> &[u8] {
        match self {
            Self::Visibility(patch) => patch.before(),
            Self::Primary(patch) => patch.before(),
            Self::Inputs(before, _) => before,
            Self::Metadata(patch) => patch.before_bytes(),
            Self::Features(patch) | Self::Filtered(patch, _) => patch.before(),
            Self::Sequence(pair) => pair.0.before(),
        }
    }

    pub(crate) fn after(&self) -> &[u8] {
        match self {
            Self::Visibility(patch) => patch.after(),
            Self::Primary(patch) => patch.after(),
            Self::Inputs(_, after) => after,
            Self::Metadata(patch) => patch.after_bytes(),
            Self::Sequence(pair) => pair.1.after(),
            Self::Features(patch) | Self::Filtered(patch, _) => patch.after(),
        }
    }
}

/// The native proof and immutable endpoints of one unified XLS write.
pub(crate) struct WriteCommit {
    pub(crate) before: Xls,
    pub(crate) after: Xls,
    pub(crate) patch: StepPatch,
    pub(crate) operations: usize,
    pub(crate) snapshot_bytes: usize,
}

#[derive(Debug, Clone)]
enum CellAssignment {
    Value(NativeValue),
    Retype(crate::format::workbook::cell_type::CellType),
    Runs(super::runs::Runs),
    Clear,
    /// A formula expression without its leading `=`.
    Formula(String),
    /// The formatting fields of a single cell assignment.
    Format(CellAppearance),
    Noop,
}

#[derive(Debug, Clone)]
struct CellPlan {
    assignment: CellAssignment,
    staged_bytes: usize,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
struct CellTarget {
    sheet: usize,
    reference: Reference,
    present: bool,
    formula: bool,
}

/// Stable cell identity for coalescing.  Presence is a property of the
/// authored state, not of the address: remove/reinsert must resolve to this
/// same key so a signed cancellation can be recognized.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
struct CellIdentity {
    sheet: usize,
    reference: Reference,
}

impl CellTarget {
    fn identity(self) -> CellIdentity {
        CellIdentity {
            sheet: self.sheet,
            reference: self.reference,
        }
    }
}

const WRITE_ENTRY_OVERHEAD: usize = 64;

/// Admit one scalar cell or worksheet-name mutation and publish it through
/// the native immutable XLS package owner.
pub(crate) fn set_with_limits<'p, 'v>(
    file: &Xls,
    mut target: TargetArg<'p>,
    props: impl IntoProps<'v>,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    if crate::format::ole_metadata::is_target(&target) {
        file.refuse_read_only("setting document properties")?;
    }
    file.admit_edit_for_write()?;
    if target.is_selector()
        && let Some(tab) = crate::path::resolve::sheet_target(&Nav::new(file), &target)?
    {
        target = tab;
    }
    let props = Props::from_props(props)?;

    // `/metadata` names the document properties unless the call carries a
    // sheet property: a worksheet named `metadata` stays renamable there.
    let root = target
        .path()
        .is_some_and(|path| path.path().is_absolute() && path.path().steps().is_empty());
    if root
        && props.iter().any(|(k, _)| {
            k.as_str()
                .eq_ignore_ascii_case("workbook.dateCompatibility")
                || k.as_str().eq_ignore_ascii_case("datecompatibility")
        })
    {
        return Err(Error::new(
            Code::UnsupportedProperty,
            "BIFF8 has no date compatibility switch independent of the date system",
        )
        .with_property_wire("workbook.dateCompatibility")
        .with_format(FileFormat::Xls));
    }
    let result = if crate::format::ole_metadata::is_target(&target) && !is_sheet_property(&props) {
        file.set_metadata(&props, limits)
    } else if root
        && props.iter().any(|(key, _)| {
            super::spec::WORKBOOK_WRITE_TABLE
                .lookup(key.as_str())
                .is_some()
        })
    {
        file.set_workbook(&props, limits)
    } else if merges::has_merge(&props) {
        merges::set(file, target, &props, limits)
    } else if let Some(commit) = file.try_set_name(&target, &props, limits)? {
        Ok(commit)
    } else if let Some(commit) = file.try_set_feature(&target, &props, limits)? {
        Ok(commit)
    } else if let Some(commit) = super::layout::set_layout(file, &target, &props, limits)? {
        Ok(commit)
    } else if is_sheet_property(&props) {
        set_sheet_with_limits(file, target, &props, limits)
    } else {
        set_cells_with_limits(file, target, &props, limits)
    };
    file.check_source_for_write()?;
    result
}

/// Remove existing stored cells selected by a path, range, or scoped query.
/// Missing coordinates are exact no-ops; all present coordinates are removed
/// by one native transaction so row and worksheet neighbors never shift.
pub(crate) fn remove_with_limits(
    file: &Xls,
    mut target: TargetArg<'_>,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    file.admit_edit_for_write()?;
    if target.is_selector()
        && let Some(tab) = crate::path::resolve::sheet_target(&Nav::new(file), &target)?
    {
        target = tab;
    }
    if let Some(commit) = file.try_remove_feature(&target, limits)? {
        return Ok(commit);
    }
    if let Some(commit) = super::structure::remove_sheet(file, &target, limits)? {
        return Ok(commit);
    }
    if let Some(commit) = super::layout::remove_axis(file, &target, limits)? {
        return Ok(commit);
    }
    remove_cells(file, &target, limits)
}

pub(super) fn remove_cells(
    file: &Xls,
    target: &TargetArg<'_>,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    let targets = resolve_removal_targets(file, target, limits)?;
    let mut tables = table_cells::Changes::default();
    let staged = targets
        .len()
        .checked_mul(WRITE_ENTRY_OVERHEAD)
        .ok_or_else(|| staged_limit(usize::MAX, limits.max_staged_bytes()))?;
    if staged > limits.max_staged_bytes() {
        return Err(staged_limit(staged, limits.max_staged_bytes()));
    }
    if targets.is_empty() || !targets.iter().any(|target| target.present) {
        return no_op(file, limits);
    }
    if limits.max_operations() < 1 {
        return Err(operation_limit(1, limits.max_operations()));
    }
    file.preflight_snapshot_bytes(limits.max_snapshot_bytes(), staged)?;
    let mut edit = file
        .editable_package_for_write_with_snapshot_limit(limits.max_snapshot_bytes())?
        .edit()
        .map_err(native_edit_error)?;
    for target in targets {
        if target.present {
            tables.track(file, target.sheet, target.reference)?;
            edit.remove_cell(
                Selector::Position(Position::new(target.sheet)),
                target.reference,
            )
            .map_err(native_edit_error)?;
        }
    }
    let native = edit.commit().map_err(|error| match error {
        litchi_xls::package::edit::Error::CellValues(litchi_xls::Error::UnsupportedFeature(
            reason,
        )) => Error::new(
            Code::UnsupportedCapability,
            reason.replacen("edit the entire", "remove the entire", 1),
        )
        .with_format(FileFormat::Xls),
        other => native_edit_error(other),
    })?;
    tables.finish(finish_commit(file, native, 1, limits)?, None, limits)
}

/// Font-size coercion rounds to an EMU. Check the authored value first,
/// including digits too small to survive conversion to a floating point number.
pub(super) fn exact_font_size(value: &PropValue<'_>) -> bool {
    let points = match value {
        PropValue::Number(points) => *points,
        PropValue::Text(text) => {
            let text = text.trim();
            let number = match text.split_at_checked(text.len().saturating_sub(2)) {
                Some((n, unit)) if unit.eq_ignore_ascii_case("pt") => n.trim_end(),
                _ => text,
            };
            let Ok(points) = number.parse::<f64>() else {
                return false;
            };
            let (mantissa, exponent) = match number.split_once(['e', 'E']) {
                Some((mantissa, exp)) => {
                    let Ok(exp) = exp.parse::<i64>() else {
                        return false;
                    };
                    (mantissa, exp)
                },
                None => (number, 0),
            };
            let decimals = mantissa.split_once('.').map_or(0, |(_, f)| f.len());
            let zeros = mantissa
                .bytes()
                .rev()
                .filter(|b| *b != b'.')
                .take_while(|b| *b == b'0')
                .count();
            if (decimals as i64 - zeros as i64).saturating_sub(exponent) > 2 {
                return false;
            }
            points
        },
        PropValue::Length(length) => {
            return length.emu() % 635 == 0 && (20..=8191).contains(&(length.emu() / 635));
        },
        // Integer inputs are exact in the registry's admitted range.
        _ => return true,
    };
    (1.0..=409.55).contains(&points) && (points * 20.0).round() / 20.0 == points
}

pub(super) fn validate_cell_text(value: &str) -> Result<()> {
    if value.encode_utf16().count() > 32_767 {
        return Err(Error::new(
            Code::InvalidValue,
            "XLS cell text exceeds 32,767 UTF-16 code units",
        )
        .with_format(FileFormat::Xls)
        .with_property_wire("value"));
    }
    if !litchi_core::xml::is_xml_text(value) {
        return Err(invalid_scalar());
    }
    Ok(())
}

fn native_value_bytes(value: &NativeValue) -> usize {
    match value {
        NativeValue::Text(value) => value.len(),
        _ => 8,
    }
}

fn resolve_cell_targets(
    file: &Xls,
    target: &TargetArg<'_>,
    limits: &SemanticLimits,
    formula: Option<&str>,
    nav: Nav<'_>,
) -> Result<Vec<CellTarget>> {
    let mut targets = Vec::new();
    let mut seen = HashSet::new();
    let mut non_cell = false;
    if let Some(path) = target.path() {
        let node = crate::path::resolve::get(&nav, path)?;
        append_cell_node(
            &mut targets,
            &mut seen,
            &mut non_cell,
            node,
            limits,
            formula,
        )?;
    } else if let Some(query) = target.query() {
        let walk = crate::query::run(Nav::new(file), query)?;
        if !walk.plan().diagnostics().is_empty() {
            return Err(invalid_query());
        }
        for node in walk.write_targets(Code::UnsupportedElement) {
            append_cell_node(
                &mut targets,
                &mut seen,
                &mut non_cell,
                node?,
                limits,
                formula,
            )?;
        }
    } else {
        return Err(empty_target());
    }
    file.check_source()?;
    if non_cell {
        return Err(Error::new(
            Code::UnsupportedElement,
            "an XLS cell write target must be a cell or range",
        )
        .with_format(FileFormat::Xls));
    }
    Ok(targets)
}

fn resolve_removal_targets(
    file: &Xls,
    target: &TargetArg<'_>,
    limits: &SemanticLimits,
) -> Result<Vec<CellTarget>> {
    resolve_cell_targets(file, target, limits, None, Nav::new(file)).map_err(|error| {
        if error.code() == Code::UnsupportedElement {
            Error::new(
                Code::UnsupportedCapability,
                "XLS removal supports worksheet tabs, empty rows and columns, stored cells and ranges",
            )
            .with_format(FileFormat::Xls)
        } else {
            error
        }
    })
}

fn append_cell_node(
    targets: &mut Vec<CellTarget>,
    seen: &mut HashSet<(usize, Reference)>,
    non_cell: &mut bool,
    node: Node<'_>,
    limits: &SemanticLimits,
    expression: Option<&str>,
) -> Result<()> {
    match node.element() {
        Kind::Cell => {
            let Some((column, row)) = node.cell() else {
                return Err(
                    Error::new(Code::InvalidPath, "the XLS cell reference is invalid")
                        .with_format(FileFormat::Xls),
                );
            };
            let reference = Reference::new(row, column).map_err(native_value_error)?;
            // Compiling the same formula again discards its cache.
            let state = node.cell_state()?;
            if let (Some(text), CellState::Stored(cell)) = (expression, state)
                && cell.formula_text == Some(text)
                && !formula_needs_repair(node.file(), node.sheet_position(), (row, column))?
            {
                return Ok(());
            }
            let (present, formula) = cell_state_facts(state);
            append_cell_target(
                targets,
                seen,
                node.sheet_position(),
                reference,
                present,
                formula,
                limits,
            )
        },
        Kind::Range => {
            let Item::Range(range) = node.item() else {
                return Err(Error::new(Code::InvalidPath, "the XLS range is invalid")
                    .with_format(FileFormat::Xls));
            };
            let (first_row, first_column, last_row, last_column) = range.rect;
            let rows = last_row.saturating_sub(first_row).saturating_add(1) as usize;
            let columns = last_column.saturating_sub(first_column).saturating_add(1) as usize;
            let area = rows
                .checked_mul(columns)
                .ok_or_else(|| expanded_limit(usize::MAX, limits.max_expanded_targets()))?;
            let total = targets.len().checked_add(area).unwrap_or(usize::MAX);
            if area > limits.max_expanded_targets() || total > limits.max_expanded_targets() {
                return Err(expanded_limit(total, limits.max_expanded_targets()));
            }
            targets
                .try_reserve(area)
                .map_err(|_| allocation("XLS range cell targets"))?;
            seen.try_reserve(area)
                .map_err(|_| allocation("XLS range cell identities"))?;
            for row in first_row..=last_row {
                for column in first_column..=last_column {
                    let reference = Reference::new(row, column).map_err(native_value_error)?;
                    let cell = range.grid.record((row, column));
                    if let (Some(text), Some(cell)) = (expression, cell)
                        && cell.formula_text.as_deref() == Some(text)
                        && !formula_needs_repair(node.file(), node.sheet_position(), (row, column))?
                    {
                        continue;
                    }
                    let (present, formula) =
                        cell.map_or((false, false), |cell| (true, cell.formula));
                    append_cell_target(
                        targets,
                        seen,
                        node.sheet_position(),
                        reference,
                        present,
                        formula,
                        limits,
                    )?;
                }
            }
            Ok(())
        },
        _ => {
            *non_cell = true;
            Ok(())
        },
    }
}

/// Whether writing the formula of the cell again makes Excel calculate it.
fn formula_needs_repair(file: &Xls, sheet: usize, at: (u32, u32)) -> Result<bool> {
    Ok(super::owner::SheetHandle::at(file, sheet)?
        .map(|handle| {
            handle
                .eager_worksheet()
                .map(|sheet| sheet.get_cell(at.0, at.1))
        })
        .transpose()?
        .flatten()
        .is_some_and(litchi_xls::Cell::formula_needs_repair))
}

fn append_cell_target(
    targets: &mut Vec<CellTarget>,
    seen: &mut HashSet<(usize, Reference)>,
    sheet: usize,
    reference: Reference,
    present: bool,
    formula: bool,
    limits: &SemanticLimits,
) -> Result<()> {
    if seen.contains(&(sheet, reference)) {
        return Ok(());
    }
    let count = targets
        .len()
        .checked_add(1)
        .ok_or_else(|| expanded_limit(usize::MAX, limits.max_expanded_targets()))?;
    if count > limits.max_expanded_targets() {
        return Err(expanded_limit(count, limits.max_expanded_targets()));
    }
    targets
        .try_reserve(1)
        .map_err(|_| allocation("XLS cell targets"))?;
    seen.try_reserve(1)
        .map_err(|_| allocation("XLS cell target identities"))?;
    seen.insert((sheet, reference));
    targets.push(CellTarget {
        sheet,
        reference,
        present,
        formula,
    });
    Ok(())
}

fn cell_state_facts(state: CellState<'_>) -> (bool, bool) {
    match state {
        CellState::Stored(cell) => (true, cell.formula),
        CellState::Missing | CellState::Stub => (false, false),
    }
}

pub(super) fn finish_commit(
    file: &Xls,
    native: litchi_xls::Commit,
    fallback_operations: usize,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    file.check_source_for_write()?;
    let changed = native.diagnostics().changed();
    // Native diagnostics count physical edits and therefore become zero for
    // an exact signed identity patch. Keep the authored leaf count as the
    // fallback even when the final package is unchanged.
    let operations = native
        .diagnostics()
        .operation_count()
        .max(fallback_operations);
    let native_snapshot_bytes = native.patch().retained_bytes();
    if native_snapshot_bytes > limits.max_snapshot_bytes() {
        return Err(snapshot_limit(
            native_snapshot_bytes,
            limits.max_snapshot_bytes(),
        ));
    }
    let (package, patch) = native.into_parts();
    if !changed && file.signature() == crate::format::signature::Signature::Signed {
        // The write owner is an unsigned private copy. Rebuild the identity
        // patch over the retained signed package so native replay and the
        // facade compare the same physical base bytes.
        let original = file.original_package_for_noop()?;
        let minimum = file
            .retained_source_len()
            .saturating_mul(2)
            .saturating_add(size_of::<litchi_xls::Patch>())
            .saturating_add(size_of::<litchi_xls::package::edit::Edit>());
        if minimum > limits.max_snapshot_bytes() {
            return Err(snapshot_limit(minimum, limits.max_snapshot_bytes()));
        }
        let (package, patch) = original
            .edit()
            .map_err(native_edit_error)?
            .commit()
            .map_err(native_edit_error)?
            .into_parts();
        return finish_parts(
            file,
            package,
            patch,
            operations,
            fallback_operations,
            native_snapshot_bytes,
            limits,
        );
    }
    finish_parts(
        file,
        package,
        patch,
        operations,
        fallback_operations,
        native_snapshot_bytes,
        limits,
    )
}

fn finish_parts(
    file: &Xls,
    package: litchi_xls::Package,
    patch: litchi_xls::Patch,
    operations: usize,
    fallback_operations: usize,
    prior_snapshot_bytes: usize,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    let changed = !patch.is_noop();
    // The public operation bound counts mutation calls, not the native
    // resource/cell operations needed to implement each call.
    if fallback_operations > limits.max_operations() {
        return Err(operation_limit(
            fallback_operations,
            limits.max_operations(),
        ));
    }
    let snapshot_bytes = prior_snapshot_bytes.max(patch.retained_bytes());
    if snapshot_bytes > limits.max_snapshot_bytes() {
        return Err(snapshot_limit(snapshot_bytes, limits.max_snapshot_bytes()));
    }
    let after = if changed {
        file.with_package(package)?
    } else {
        file.clone()
    };
    file.check_source_for_write()?;
    Ok(WriteCommit {
        before: file.clone(),
        after,
        patch: StepPatch::Primary(patch),
        operations,
        snapshot_bytes,
    })
}

fn no_op(file: &Xls, limits: &SemanticLimits) -> Result<WriteCommit> {
    let native = file
        .editable_package_for_write_with_snapshot_limit(limits.max_snapshot_bytes())?
        .edit()
        .map_err(native_edit_error)?
        .commit()
        .map_err(native_edit_error)?;
    finish_commit(file, native, 0, limits)
}

fn duplicate_cell_property(property: &'static str) -> Error {
    Error::new(
        Code::InvalidArgument,
        "the same XLS cell property was supplied more than once",
    )
    .with_format(FileFormat::Xls)
    .with_property_wire(property)
}

/// Excel's formula-text bound (8,192 characters); the BIFF8 token bound is
/// checked by the native tokenizer.
const MAX_FORMULA_UNITS: usize = 8_192;

fn invalid_formula() -> Error {
    Error::new(
        Code::InvalidValue,
        "an XLS formula requires a nonempty expression with at most one leading '='",
    )
    .with_format(FileFormat::Xls)
    .with_property_wire("formula")
}

/// Map a native formula refusal: an expression the BIFF8 tokenizer cannot
/// encode is an invalid value, not a corrupt workbook.
fn formula_error(error: litchi_xls::package::edit::Error) -> Error {
    use litchi_xls::package::edit::Error as Native;
    match &error {
        Native::CellValues(litchi_xls::Error::UnsupportedFeature(reason)) => {
            Error::new(Code::UnsupportedProperty, reason.clone())
                .with_format(FileFormat::Xls)
                .with_property_wire("formula")
        },
        Native::CellValues(litchi_xls::Error::InvalidFormula(reason)) => {
            Error::new(Code::InvalidValue, reason.clone())
                .with_format(FileFormat::Xls)
                .with_property_wire("formula")
        },
        Native::CellValues(
            litchi_xls::Error::InvalidCellReference(_) | litchi_xls::Error::InvalidData(_),
        ) => Error::new(
            Code::InvalidValue,
            "the XLS formula expression cannot be encoded as BIFF8 tokens",
        )
        .with_format(FileFormat::Xls)
        .with_property_wire("formula")
        .with_suggestion(
            "use same-sheet references, numbers, text, operators and built-in functions",
        ),
        _ => native_edit_error(error),
    }
}

fn invalid_scalar() -> Error {
    Error::new(
        Code::InvalidValue,
        "XLS cell values support text, bool, and finite BIFF8 numbers",
    )
    .with_format(FileFormat::Xls)
    .with_property_wire("value")
}

fn empty_target() -> Error {
    Error::new(Code::InvalidArgument, "the mutation target is empty").with_format(FileFormat::Xls)
}

fn allocation(resource: &'static str) -> Error {
    Error::new(
        Code::InternalError,
        "could not allocate XLS mutation targets",
    )
    .with_format(FileFormat::Xls)
    .with_suggestion(resource)
}

fn expanded_limit(observed: usize, maximum: usize) -> Error {
    Error::from(TransactionError::Limit {
        kind: LimitKind::ExpandedTargets,
        observed,
        maximum,
    })
    .with_format(FileFormat::Xls)
}

pub(super) fn staged_limit(observed: usize, maximum: usize) -> Error {
    Error::from(TransactionError::Limit {
        kind: LimitKind::StagedBytes,
        observed,
        maximum,
    })
    .with_format(FileFormat::Xls)
}

pub(super) fn snapshot_limit(observed: usize, maximum: usize) -> Error {
    Error::from(TransactionError::Limit {
        kind: LimitKind::SnapshotBytes,
        observed,
        maximum,
    })
    .with_format(FileFormat::Xls)
}

fn operation_limit(observed: usize, maximum: usize) -> Error {
    Error::from(TransactionError::Limit {
        kind: LimitKind::Operations,
        observed,
        maximum,
    })
    .with_format(FileFormat::Xls)
}

fn native_error(error: litchi_xls::package::edit::Error) -> Error {
    Error::from(error).with_format(FileFormat::Xls)
}

pub(super) fn native_edit_error(error: litchi_xls::package::edit::Error) -> Error {
    native_error(error)
}

fn native_value_error(error: litchi_xls::Error) -> Error {
    Error::from(error).with_format(FileFormat::Xls)
}

fn invalid_query() -> Error {
    Error::new(
        Code::InvalidSelector,
        "the mutation selector contains an unsupported predicate",
    )
    .with_format(FileFormat::Xls)
}

/// Native-package coalescing for direct XLS cell mutations.
///
/// The unified target resolver remains the admission authority.  Once a
/// mutation has been proven to be one direct cell path, the run owns one
/// `Package::Edit` and appends disjoint cell operations to it.  A repeated
/// coordinate is a barrier: the following command is re-resolved only after
/// the preceding native edit has been published, which preserves insert,
/// remove, and missing-cell semantics.
/// CSV/TSV import through one native edit.
pub(crate) mod find;
pub(crate) mod import;
#[cfg(feature = "eval")]
pub(crate) mod refresh;

pub(crate) mod coalesce;
