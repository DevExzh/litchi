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
use litchi_xls::sheet_features::edit::{CellAppearance, Edit as SheetEdit, PageChange};
use litchi_xls::writer::FrozenPanes;

use super::node::{CellState, Item, Node};
use super::spec::{CELL_WRITE_TABLE, CellSetter, Kind, SHEET_WRITE_TABLE, SheetSetter};
use super::{Nav, Xls};
use crate::error::{Code, Error, Result};
use crate::props::{IntoProps, PropValue, Props};
use crate::registry::{Access, Operation};
use crate::target::TargetArg;
use crate::transaction::{Error as TransactionError, LimitKind, SemanticLimits};
use crate::value::Scalar;

mod cell_add;
pub(super) use cell_add::add_cell;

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
    /// A tab visibility edit.
    Visibility(litchi_xls::sheet_visibility::Patch),
    /// A metadata edit.
    Metadata(litchi_xls::package::metadata::Patch),
    /// A worksheet-feature edit.
    Features(litchi_xls::sheet_features::edit::Patch),
    /// The inserted tab and its color are one authored operation.
    ColoredSheet(Box<StepPatch>, litchi_xls::sheet_features::edit::Patch),
}

impl StepPatch {
    pub(crate) fn before(&self) -> &[u8] {
        match self {
            Self::Visibility(patch) => patch.before(),
            Self::Primary(patch) => patch.before(),
            Self::Metadata(patch) => patch.before_bytes(),
            Self::Features(patch) => patch.before(),
            Self::ColoredSheet(insert, _) => insert.before(),
        }
    }

    pub(crate) fn after(&self) -> &[u8] {
        match self {
            Self::Visibility(patch) => patch.after(),
            Self::Primary(patch) => patch.after(),
            Self::Metadata(patch) => patch.after_bytes(),
            Self::Features(patch) | Self::ColoredSheet(_, patch) => patch.after(),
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

#[derive(Debug, Clone)]
enum SheetAssignment {
    Name(String),
    Visibility(litchi_xls::SheetVisibility),
    Settings(SheetSettings),
}

#[derive(Debug, Clone, Default)]
struct SheetSettings {
    zoom: Option<u16>,
    rtl: Option<bool>,
    freeze: Option<FrozenPanes>,
    page: Option<PageChange>,
}

impl SheetSettings {
    fn stage(&self, edit: &mut SheetEdit, sheet: usize) -> Result<()> {
        use super::feature_write::native;
        if self.zoom.is_some() || self.rtl.is_some() {
            edit.set_sheet_view(sheet, self.zoom, self.rtl)
                .map_err(native)?;
        }
        if let Some(panes) = self.freeze {
            edit.set_frozen_panes(sheet, panes).map_err(native)?;
        }
        if let Some(page) = &self.page {
            edit.set_sheet_page(sheet, page).map_err(native)?;
        }
        Ok(())
    }
}

fn settings(assignment: &mut Option<SheetAssignment>) -> Result<&mut SheetSettings> {
    match assignment.get_or_insert_with(|| SheetAssignment::Settings(SheetSettings::default())) {
        SheetAssignment::Settings(settings) => Ok(settings),
        _ => Err(mixed_view_properties()),
    }
}

/// Probe the values on a fresh worksheet, never on the potentially protected
/// input sheet. Keep valid neighbors when the reader accepted a non-writable value.
pub(crate) fn dump_sheet_settings(
    template: &mut Option<litchi_xls::Package>,
    props: Props<'static>,
    path: &str,
    warnings: &mut Vec<Error>,
) -> Result<Props<'static>> {
    if props.is_empty() {
        return Ok(props);
    }
    let blank = match template {
        Some(blank) => blank,
        None => template.insert(litchi_xls::Package::new()?),
    };
    let mut edit = blank
        .edit_sheet_features()
        .map_err(super::feature_write::native)?;
    let mut kept = Props::with_capacity(props.len());
    let limits = SemanticLimits::default();
    for pair in props {
        let single = std::slice::from_ref(&pair);
        if matches!(admit_sheet_property(single, &limits),
            Ok((SheetAssignment::Settings(settings), _)) if settings.stage(&mut edit, 0).is_ok())
        {
            kept.push(pair.0, pair.1);
        } else {
            let key = pair.0;
            warnings.push(
                Error::new(
                    Code::UnsupportedProperty,
                    format!(
                        "dump skipped {} at {path} because the XLS writer cannot store its value",
                        key.as_str()
                    ),
                )
                .with_property_wire(key.as_str())
                .with_format(FileFormat::Xls),
            );
        }
    }
    Ok(kept)
}

const WRITE_ENTRY_OVERHEAD: usize = 64;

/// Admit one scalar cell or worksheet-name mutation and publish it through
/// the native immutable XLS package owner.
pub(crate) fn set_with_limits<'p, 'v>(
    file: &Xls,
    target: TargetArg<'p>,
    props: impl IntoProps<'v>,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    if crate::format::ole_metadata::is_target(&target) {
        file.refuse_read_only("setting document properties")?;
    }
    file.admit_edit_for_write()?;
    let props = Props::from_props(props)?;

    // `/metadata` names the document properties unless the call carries a
    // sheet property: a worksheet named `metadata` stays renamable there.
    let result = if crate::format::ole_metadata::is_target(&target) && !is_sheet_property(&props) {
        file.set_metadata(&props, limits)
    } else if target
        .path()
        .is_some_and(|path| path.path().is_absolute() && path.path().steps().is_empty())
        && props.iter().any(|(key, _)| {
            super::spec::WORKBOOK_WRITE_TABLE
                .lookup(key.as_str())
                .is_some()
        })
    {
        file.set_workbook(&props, limits)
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
    target: TargetArg<'_>,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    file.admit_edit_for_write()?;
    if let Some(commit) = file.try_remove_feature(&target, limits)? {
        return Ok(commit);
    }
    if let Some(commit) = super::structure::remove_sheet(file, &target, limits)? {
        return Ok(commit);
    }
    if let Some(commit) = super::layout::remove_axis(file, &target, limits)? {
        return Ok(commit);
    }
    let targets = resolve_removal_targets(file, &target, limits)?;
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
    if targets
        .iter()
        .any(|target| target.present && target.formula)
    {
        return Err(Error::new(
            Code::UnsupportedCapability,
            "formula cells require a dependency-aware removal handler",
        )
        .with_format(FileFormat::Xls));
    }

    file.preflight_snapshot_bytes(limits.max_snapshot_bytes(), staged)?;
    let mut edit = file
        .editable_package_for_write_with_snapshot_limit(limits.max_snapshot_bytes())?
        .edit()
        .map_err(native_edit_error)?;
    for target in targets {
        if target.present {
            edit.remove_cell(
                Selector::Position(Position::new(target.sheet)),
                target.reference,
            )
            .map_err(native_edit_error)?;
        }
    }
    let native = edit.commit().map_err(native_edit_error)?;
    finish_commit(file, native, 1, limits)
}

fn is_sheet_property(props: &Props<'_>) -> bool {
    props
        .iter()
        .any(|(key, _)| SHEET_WRITE_TABLE.lookup(key.as_str()).is_some())
}

fn set_sheet_with_limits(
    file: &Xls,
    target: TargetArg<'_>,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    let (assignment, staged_bytes) = admit_sheet_property(props.as_slice(), limits)?;
    let positions = resolve_sheet_targets(file, &target, limits)?;
    let staged = positions
        .len()
        .checked_mul(staged_bytes)
        .ok_or_else(|| staged_limit(usize::MAX, limits.max_staged_bytes()))?;
    if staged > limits.max_staged_bytes() {
        return Err(staged_limit(staged, limits.max_staged_bytes()));
    }
    if positions.len() > 1 && matches!(assignment, SheetAssignment::Name(_)) {
        return Err(Error::new(
            Code::InvalidArgument,
            "an XLS worksheet rename requires exactly one sheet target",
        )
        .with_format(FileFormat::Xls)
        .with_property_wire("name"));
    }
    if positions.is_empty() {
        return no_op(file, limits);
    }
    if limits.max_operations() < 1 {
        return Err(operation_limit(1, limits.max_operations()));
    }
    let name = match assignment {
        SheetAssignment::Name(name) => name,
        SheetAssignment::Settings(settings) => {
            use super::feature_write::native;
            file.preflight_snapshot_bytes(limits.max_snapshot_bytes(), staged)?;
            let mut edit = file.feature_edit(limits.max_snapshot_bytes())?;
            for sheet in positions {
                settings.stage(&mut edit, sheet)?;
            }
            return file.publish_features(edit.commit().map_err(native)?, limits);
        },
        SheetAssignment::Visibility(state) => {
            file.preflight_snapshot_bytes(limits.max_snapshot_bytes(), staged)?;
            // The native selector and publisher also check workbook structure protection,
            // signed sources and the last visible worksheet.
            let package =
                file.editable_package_for_write_with_snapshot_limit(limits.max_snapshot_bytes())?;
            let mut edit = package
                .edit_sheet_visibility()
                .map_err(native_value_error)?;
            edit.set_visibility_batch(positions.iter().map(|&index| {
                (
                    litchi_xls::sheet_visibility::Selector::Position(Position::new(index)),
                    state,
                )
            }))
            .map_err(native_value_error)?;
            let native = edit.commit().map_err(native_value_error)?;
            let (package, patch) = native.into_parts();
            if patch.is_noop() {
                return no_op(file, limits);
            }
            if file.signature() == super::Signature::Signed {
                return Err(super::signature::refusal(FileFormat::Xls));
            }
            let snapshot_bytes = patch.before().len().saturating_add(patch.after().len());
            if snapshot_bytes > limits.max_snapshot_bytes() {
                return Err(snapshot_limit(snapshot_bytes, limits.max_snapshot_bytes()));
            }
            let after = file.with_package(package)?;
            file.check_source_for_write()?;
            return Ok(WriteCommit {
                before: file.clone(),
                after,
                patch: StepPatch::Visibility(patch),
                operations: 1,
                snapshot_bytes,
            });
        },
    };
    let position = positions[0];
    super::structure::validate_sheet_name(file, Some(position), &name)?;
    if file
        .worksheet_names()?
        .get(position)
        .is_some_and(|current| current == &name)
    {
        return no_op(file, limits);
    }
    file.preflight_snapshot_bytes(limits.max_snapshot_bytes(), staged)?;
    let mut edit = file
        .editable_package_for_write_with_snapshot_limit(limits.max_snapshot_bytes())?
        .edit()
        .map_err(native_edit_error)?;
    edit.rename_sheet(Selector::Position(Position::new(position)), &name)
        .map_err(native_edit_error)?;
    let native = edit.commit().map_err(native_edit_error)?;
    finish_commit(file, native, 1, limits)
}

fn set_cells_with_limits(
    file: &Xls,
    target: TargetArg<'_>,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    if super::spec::has_link(props) {
        let targets = resolve_cell_targets(file, &target, limits)?;
        let [cell] = targets.as_slice() else {
            return Err(
                Error::new(Code::InvalidArgument, "a hyperlink edit needs one cell")
                    .with_format(FileFormat::Xls),
            );
        };
        return file.set_cell_link(cell.sheet, cell.reference, props, limits);
    }
    let plan = admit_cell_property(props, limits)?;
    let targets = resolve_cell_targets(file, &target, limits)?;
    let staged = targets
        .len()
        .checked_mul(plan.staged_bytes)
        .ok_or_else(|| staged_limit(usize::MAX, limits.max_staged_bytes()))?;
    if staged > limits.max_staged_bytes() {
        return Err(staged_limit(staged, limits.max_staged_bytes()));
    }
    if targets.is_empty() {
        return no_op(file, limits);
    }
    if matches!(&plan.assignment, CellAssignment::Noop) {
        return no_op(file, limits);
    }
    if limits.max_operations() < 1 {
        return Err(operation_limit(1, limits.max_operations()));
    }
    if let CellAssignment::Format(change) = &plan.assignment {
        file.preflight_snapshot_bytes(limits.max_snapshot_bytes(), staged)?;
        if change.number_format.is_some() || change.font != Default::default() {
            let cells: Vec<_> = targets.iter().map(|t| (t.sheet, t.reference)).collect();
            return file.set_appearance(&cells, change, limits);
        }
        // Formatting rewrites only the cell's XF reference, so formula cells
        // and absent coordinates are admitted alike.
        let mut edit = file
            .editable_package_for_write_with_snapshot_limit(limits.max_snapshot_bytes())?
            .edit()
            .map_err(native_edit_error)?;
        for target in targets {
            edit.set_cell_format(
                Selector::Position(Position::new(target.sheet)),
                target.reference,
                &change.format,
            )
            .map_err(|error| format_error(error, change))?;
        }
        let native = edit.commit().map_err(native_edit_error)?;
        return finish_commit(file, native, 1, limits);
    }
    file.preflight_snapshot_bytes(limits.max_snapshot_bytes(), staged)?;
    let mut edit = file
        .editable_package_for_write_with_snapshot_limit(limits.max_snapshot_bytes())?
        .edit()
        .map_err(native_edit_error)?;
    if let CellAssignment::Formula(expression) = &plan.assignment {
        // Each coordinate is written once: an absent cell gains a Formula,
        // and a scalar cell is replaced with one keeping its XF.
        for target in targets {
            edit.set_formula(
                Selector::Position(Position::new(target.sheet)),
                target.reference,
                expression,
            )
            .map_err(formula_error)?;
        }
        let native = edit.commit().map_err(native_edit_error)?;
        return finish_commit(file, native, 1, limits);
    }
    for target in targets {
        let selector = Selector::Position(Position::new(target.sheet));
        if matches!(&plan.assignment, CellAssignment::Clear) {
            // Keep an explicit BIFF8 blank record so the existing cell's
            // style survives and the read projection retains its `empty`
            // fact. A virtual coordinate is already clear and stays a no-op.
            if target.present {
                edit.set_value(selector, target.reference, NativeValue::Blank)
                    .map_err(native_edit_error)?;
            }
            continue;
        }
        let value = match &plan.assignment {
            CellAssignment::Value(value) => value.clone(),
            CellAssignment::Clear => unreachable!("clear handled above"),
            CellAssignment::Formula(_) => unreachable!("formula handled above"),
            CellAssignment::Format(_) => unreachable!("format handled above"),
            CellAssignment::Noop => unreachable!("no-op handled above"),
        };
        if target.present {
            edit.set_value(selector, target.reference, value)
                .map_err(native_edit_error)?;
        } else {
            edit.insert_cell(selector, target.reference, value)
                .map_err(native_edit_error)?;
        }
    }
    let native = edit.commit().map_err(native_edit_error)?;
    finish_commit(file, native, 1, limits)
}

fn title_band(text: &str, rows: bool) -> Option<(u16, u16)> {
    let index = |s: &str| {
        if rows {
            let s = s.strip_prefix('$').unwrap_or(s);
            if !s.bytes().all(|b| b.is_ascii_digit()) {
                return None;
            }
            u16::try_from(s.parse::<u32>().ok()?.checked_sub(1)?).ok()
        } else {
            let col = litchi_sheet::Column::from_a1(s).ok()?.get();
            u8::try_from(col).ok().map(u16::from)
        }
    };
    let (a, b) = text.split_once(':')?;
    let (a, b) = (index(a)?, index(b)?);
    (a <= b).then_some((a, b))
}

fn freeze_anchor(value: Option<Scalar<'_>>) -> Result<FrozenPanes> {
    use litchi_xls::writer::{Column, Row};
    let invalid = || {
        Error::new(
            Code::InvalidValue,
            "expected an XLS cell in A1:IV65536 or none",
        )
    };
    let text = match value {
        None => "",
        Some(Scalar::Text(text)) => text.trim(),
        _ => return Err(invalid()),
    };
    let (row, column) = if text.is_empty()
        || text.eq_ignore_ascii_case("none")
        || text.eq_ignore_ascii_case("false")
    {
        (0, 0)
    } else {
        let cell = litchi_core::selector::CellRef::parse(text).ok_or_else(invalid)?;
        (
            cell.row(),
            u16::try_from(cell.column()).map_err(|_| invalid())?,
        )
    };
    Ok(FrozenPanes::new(
        Row::new(row).map_err(|_| invalid())?,
        Column::new(column).map_err(|_| invalid())?,
    ))
}

fn admit_sheet_property(
    props: &[(crate::Key<'_>, PropValue<'_>)],
    limits: &SemanticLimits,
) -> Result<(SheetAssignment, usize)> {
    let mut assignment = None;
    let mut seen = [false; super::spec::SHEET_PROPS.len() + 1];
    let mut staged_bytes = WRITE_ENTRY_OVERHEAD;
    for (key, value) in props {
        let (_, entry) = SHEET_WRITE_TABLE.resolve(key.as_str()).map_err(|error| {
            error
                .with_format(FileFormat::Xls)
                .with_property_wire(key.as_str().to_owned())
        })?;
        let entry = *entry;
        entry
            .prepare(Operation::Set, value, |setter, value| match setter {
                SheetSetter::Page(i) => {
                    if std::mem::replace(&mut seen[i], true) {
                        return Err(duplicate_sheet_property().with_property_wire(entry.spec.name));
                    }
                    let page = settings(&mut assignment)?.page.get_or_insert_default();
                    let invalid = || {
                        Error::new(Code::InvalidValue, "invalid XLS page setting")
                            .with_property_wire(entry.spec.name)
                    };
                    if i == super::spec::TAB_COLOR {
                        page.tab_color = Some(
                            value
                                .map(|v| super::style::rgb(Some(v)).ok_or_else(invalid))
                                .transpose()?,
                        );
                        return Ok(());
                    }
                    let s = match value {
                        Some(Scalar::Bool(flag)) if i == 4 => {
                            page.protect = Some(flag);
                            return Ok(());
                        },
                        Some(Scalar::Text(s)) => s,
                        None => "",
                        _ => return Err(invalid()),
                    };
                    staged_bytes = staged_bytes.saturating_add(s.len());
                    if staged_bytes > limits.max_staged_bytes() {
                        return Err(staged_limit(staged_bytes, limits.max_staged_bytes()));
                    }
                    match i {
                        4 => page.protect = Some(false),
                        9 => {
                            let s = s.trim();
                            let mut areas = Vec::new();
                            if !s.is_empty()
                                && !s.eq_ignore_ascii_case("none")
                                && !s.eq_ignore_ascii_case("false")
                            {
                                for range in s.split(',') {
                                    areas.push(
                                        super::feature_write::parse_area(range)
                                            .ok_or_else(invalid)?,
                                    );
                                }
                            }
                            page.areas = Some(areas);
                        },
                        10 | 11 => {
                            let band = if s.is_empty() {
                                None
                            } else {
                                Some(title_band(s, i == 10).ok_or_else(invalid)?)
                            };
                            if i == 10 {
                                page.rows = Some(band);
                            } else {
                                page.columns = Some(band);
                            }
                        },
                        12 => page.header = Some(s.into()),
                        13 => page.footer = Some(s.into()),
                        _ => page.set_password(s).map_err(super::feature_write::native)?,
                    }
                    Ok(())
                },
                SheetSetter::Zoom | SheetSetter::Direction | SheetSetter::Freeze => {
                    let SheetSettings {
                        zoom, rtl, freeze, ..
                    } = settings(&mut assignment)?;
                    match (setter, value) {
                        (SheetSetter::Zoom, Some(Scalar::Int(n))) if zoom.is_none() => {
                            *zoom = Some(n as u16)
                        },
                        (SheetSetter::Direction, Some(Scalar::Token(t))) if rtl.is_none() => {
                            *rtl = Some(t == "rtl")
                        },
                        (SheetSetter::Freeze, value) if freeze.is_none() => {
                            *freeze = Some(freeze_anchor(value)?)
                        },
                        _ => {
                            return Err(Error::new(
                                Code::InvalidArgument,
                                "invalid or duplicate worksheet view property",
                            )
                            .with_property_wire(entry.spec.name));
                        },
                    }
                    Ok(())
                },
                SheetSetter::Hidden | SheetSetter::Visibility => {
                    if matches!(assignment, Some(SheetAssignment::Settings(_))) {
                        return Err(mixed_view_properties());
                    }
                    if assignment.is_some() {
                        return Err(duplicate_sheet_property());
                    }
                    use litchi_xls::SheetVisibility::{Hidden, VeryHidden, Visible};
                    let state = match (setter, value) {
                        (SheetSetter::Hidden, Some(Scalar::Bool(true))) => Hidden,
                        (SheetSetter::Hidden, Some(Scalar::Bool(false))) => Visible,
                        (SheetSetter::Visibility, Some(Scalar::Token(v) | Scalar::Text(v)))
                            if v.eq_ignore_ascii_case("veryHidden") =>
                        {
                            VeryHidden
                        },
                        (SheetSetter::Visibility, Some(Scalar::Token(v) | Scalar::Text(v)))
                            if v.eq_ignore_ascii_case("visible") =>
                        {
                            Visible
                        },
                        (SheetSetter::Visibility, Some(Scalar::Token(v) | Scalar::Text(v)))
                            if v.eq_ignore_ascii_case("hidden") =>
                        {
                            Hidden
                        },
                        _ => {
                            return Err(Error::new(
                                Code::InvalidValue,
                                "invalid worksheet tab visibility",
                            )
                            .with_property_wire(entry.spec.name));
                        },
                    };
                    assignment = Some(SheetAssignment::Visibility(state));
                    Ok(())
                },
                SheetSetter::Name => {
                    if matches!(assignment, Some(SheetAssignment::Settings(_))) {
                        return Err(mixed_view_properties());
                    }
                    if assignment.is_some() {
                        return Err(duplicate_sheet_property());
                    }
                    let Some(Scalar::Text(value)) = value else {
                        return Err(Error::new(
                            Code::InvalidValue,
                            "an XLS worksheet name requires text",
                        )
                        .with_format(FileFormat::Xls)
                        .with_property_wire("name"));
                    };
                    staged_bytes = staged_bytes
                        .checked_add(value.len())
                        .ok_or_else(|| staged_limit(usize::MAX, limits.max_staged_bytes()))?;
                    assignment = Some(SheetAssignment::Name(value.to_owned()));
                    Ok(())
                },
            })
            .map_err(|error| error.with_format(FileFormat::Xls))?;
    }
    let Some(assignment) = assignment else {
        return Err(Error::new(
            Code::InvalidArgument,
            "an XLS worksheet write requires a name, tab visibility or sheet settings",
        )
        .with_format(FileFormat::Xls));
    };
    Ok((assignment, staged_bytes))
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

fn admit_cell_property(props: &Props<'_>, limits: &SemanticLimits) -> Result<CellPlan> {
    let mut assignment = CellAssignment::Noop;
    let mut staged_bytes = WRITE_ENTRY_OVERHEAD;
    for (key, value) in props.iter() {
        let (_, entry) = CELL_WRITE_TABLE.resolve(key.as_str()).map_err(|error| {
            error
                .with_format(FileFormat::Xls)
                .with_property_wire(key.as_str().to_owned())
        })?;
        let entry = *entry;
        if matches!(entry.access, Access::SetAndAdd(CellSetter::FontSize))
            && !exact_font_size(value)
        {
            return Err(Error::new(
                Code::InvalidValue,
                "XLS font size must be 1 through 409.55 points in steps of 0.05",
            )
            .with_property_wire("font.size")
            .with_format(FileFormat::Xls));
        }
        // The shared Scalar registry preserves an exact integer only through
        // i64. BIFF8 also has an exact IEEE number domain, so retain the
        // unsigned values that round-trip through f64 (including 2^63) while
        // refusing values that would be rounded. This exception is scoped to
        // the XLS value setter; other formats keep their scalar policy.
        if matches!(entry.access, Access::SetAndAdd(CellSetter::Value))
            && let PropValue::Unsigned(value) = value
        {
            let number = *value as f64;
            if !number.is_finite() || number as u128 != u128::from(*value) {
                return Err(invalid_scalar());
            }
            stage_cell_value(
                &mut assignment,
                &mut staged_bytes,
                NativeValue::Number(number),
                limits,
            )?;
            continue;
        }
        entry
            .prepare(Operation::Set, value, |setter, value| match setter {
                CellSetter::Reference => unreachable!("ref is add-only"),
                CellSetter::Value => {
                    let native = match value {
                        Some(value) => native_scalar(value)?,
                        None => NativeValue::Blank,
                    };
                    stage_cell_value(&mut assignment, &mut staged_bytes, native, limits)
                },
                CellSetter::Clear => {
                    if !matches!(assignment, CellAssignment::Noop) {
                        return Err(Error::new(
                            Code::InvalidArgument,
                            "cell properties value and clear cannot be supplied together",
                        )
                        .with_format(FileFormat::Xls)
                        .with_property_wire("clear"));
                    }
                    let Some(Scalar::Bool(true)) = value else {
                        return Err(Error::new(Code::InvalidValue, "clear must be true")
                            .with_format(FileFormat::Xls)
                            .with_property_wire("clear"));
                    };
                    staged_bytes = staged_bytes
                        .checked_add(1)
                        .ok_or_else(|| staged_limit(usize::MAX, limits.max_staged_bytes()))?;
                    assignment = CellAssignment::Clear;
                    Ok(())
                },
                CellSetter::Bold
                | CellSetter::Italic
                | CellSetter::Strike
                | CellSetter::Subscript
                | CellSetter::Superscript
                | CellSetter::Underline
                | CellSetter::FontName
                | CellSetter::FontSize
                | CellSetter::FontColor
                | CellSetter::NumberFormat
                | CellSetter::Horizontal
                | CellSetter::Vertical
                | CellSetter::WrapText
                | CellSetter::Indent
                | CellSetter::Locked
                | CellSetter::FormulaHidden
                | CellSetter::ShrinkToFit
                | CellSetter::BorderLeft
                | CellSetter::BorderRight
                | CellSetter::BorderTop
                | CellSetter::BorderBottom
                | CellSetter::FillPattern
                | CellSetter::Fill
                | CellSetter::FillBg => {
                    let change = match &mut assignment {
                        CellAssignment::Noop => {
                            assignment = CellAssignment::Format(Default::default());
                            let CellAssignment::Format(change) = &mut assignment else {
                                unreachable!("the format assignment was just installed")
                            };
                            change
                        },
                        CellAssignment::Format(change) => change,
                        CellAssignment::Value(_)
                        | CellAssignment::Clear
                        | CellAssignment::Formula(_) => {
                            return Err(Error::new(
                                Code::InvalidArgument,
                                "XLS cell formatting is set separately from value, clear and formula",
                            )
                            .with_format(FileFormat::Xls)
                            .with_suggestion("apply the formatting in its own set call"));
                        },
                    };
                    if let Some(Scalar::Text(text)) = &value {
                        staged_bytes = staged_bytes.checked_add(text.len())
                            .filter(|&n| n <= limits.max_staged_bytes())
                            .ok_or_else(|| staged_limit(staged_bytes.saturating_add(text.len()), limits.max_staged_bytes()))?;
                    }
                    stage_format(change, setter, value)?;
                    staged_bytes = staged_bytes
                        .checked_add(8)
                        .ok_or_else(|| staged_limit(usize::MAX, limits.max_staged_bytes()))?;
                    Ok(())
                },
                CellSetter::Formula => {
                    if !matches!(assignment, CellAssignment::Noop) {
                        return Err(Error::new(
                            Code::InvalidArgument,
                            "cell properties value, clear and formula are mutually exclusive",
                        )
                        .with_format(FileFormat::Xls)
                        .with_property_wire("formula"));
                    }
                    let Some(Scalar::Text(expression)) = value else {
                        return Err(invalid_formula());
                    };
                    // OfficeCLI and the XLSX adapter spell formulas without
                    // the leading `=`; the readback omits it as well.
                    if expression.is_empty()
                        || expression.starts_with('=')
                        || expression.encode_utf16().count() > MAX_FORMULA_UNITS
                    {
                        return Err(invalid_formula());
                    }
                    staged_bytes = staged_bytes
                        .checked_add(expression.len())
                        .ok_or_else(|| staged_limit(usize::MAX, limits.max_staged_bytes()))?;
                    assignment = CellAssignment::Formula(expression.to_owned());
                    Ok(())
                },
            })
            .map_err(|error| error.with_format(FileFormat::Xls))?;
    }
    Ok(CellPlan {
        assignment,
        staged_bytes,
    })
}

/// Record one formatting assignment; each field may be named once.
pub(super) fn stage_format(
    appearance: &mut CellAppearance,
    setter: CellSetter,
    value: Option<Scalar<'_>>,
) -> Result<()> {
    use super::style;
    use litchi_xls::{FontEscapement, FontUnderline};
    let change = &mut appearance.format;
    let font = &mut appearance.font;
    let invalid = |property: &'static str| {
        Error::new(
            Code::InvalidValue,
            "the XLS cell format value is not supported",
        )
        .with_format(FileFormat::Xls)
        .with_property_wire(property)
    };
    let duplicate = |property: &'static str| {
        Error::new(
            Code::InvalidArgument,
            "the same XLS cell property was supplied more than once",
        )
        .with_format(FileFormat::Xls)
        .with_property_wire(property)
    };
    let token = |value: &Option<Scalar<'_>>| match value {
        Some(Scalar::Token(token)) => Some(*token),
        _ => None,
    };
    macro_rules! assign {
        ($field:expr, $property:literal, $value:expr) => {{
            let value = $value.ok_or_else(|| invalid($property))?;
            if $field.replace(value).is_some() {
                return Err(duplicate($property));
            }
        }};
    }
    let flag = |value: &Option<Scalar<'_>>| match value {
        Some(Scalar::Bool(on)) => Some(*on),
        _ => None,
    };
    match setter {
        CellSetter::Bold => assign!(font.bold, "font.bold", flag(&value)),
        CellSetter::Italic => assign!(font.italic, "font.italic", flag(&value)),
        CellSetter::Subscript | CellSetter::Superscript => {
            let (key, script) = if setter == CellSetter::Subscript {
                ("subscript", FontEscapement::Subscript)
            } else {
                ("superscript", FontEscapement::Superscript)
            };
            let on = flag(&value).ok_or_else(|| invalid(key))?;
            if font.escapement.is_some() {
                return Err(duplicate(key));
            }
            font.escapement = Some(if on { script } else { FontEscapement::Normal });
        },
        CellSetter::Strike => assign!(font.strike, "strike", flag(&value)),
        CellSetter::Underline => assign!(
            font.underline,
            "underline",
            match token(&value) {
                Some("single") => Some(FontUnderline::Single),
                Some("double") => Some(FontUnderline::Double),
                Some("singleAccounting") => Some(FontUnderline::SingleAccounting),
                Some("doubleAccounting") => Some(FontUnderline::DoubleAccounting),
                None if value.is_none() => Some(FontUnderline::None),
                _ => None,
            }
        ),
        CellSetter::FontColor => assign!(font.color, "font.color", style::rgb(value)),
        CellSetter::FontSize => assign!(
            font.height_twips,
            "font.size",
            match value {
                Some(Scalar::Length(n)) if n.emu() % 635 == 0 => u16::try_from(n.emu() / 635)
                    .ok()
                    .filter(|n| (20..=8191).contains(n)),
                _ => None,
            }
        ),
        CellSetter::FontName => assign!(
            font.name,
            "font.name",
            match value {
                Some(Scalar::Text(name))
                    if litchi_xls::sheet_features::edit::FontChange::is_valid_name(name) =>
                    Some(name.to_owned()),
                _ => None,
            }
        ),
        CellSetter::NumberFormat => assign!(
            appearance.number_format,
            "numberformat",
            match value {
                Some(Scalar::Text(code)) if litchi_xls::NumberFormat::is_valid_code(code) =>
                    Some(code.to_owned()),
                None => Some("General".to_owned()),
                _ => None,
            }
        ),
        CellSetter::Horizontal => assign!(
            change.horizontal,
            "alignment.horizontal",
            token(&value).and_then(style::horizontal)
        ),
        CellSetter::Vertical => assign!(
            change.vertical,
            "alignment.vertical",
            token(&value).and_then(style::vertical)
        ),
        CellSetter::WrapText => assign!(change.wrap_text, "alignment.wrapText", flag(&value)),
        CellSetter::Indent => assign!(
            change.indent,
            "alignment.indent",
            match value {
                Some(Scalar::Int(value)) => u8::try_from(value).ok().filter(|value| *value <= 15),
                _ => None,
            }
        ),
        CellSetter::Locked => assign!(change.locked, "protection.locked", flag(&value)),
        CellSetter::FormulaHidden => {
            assign!(change.formula_hidden, "protection.hidden", flag(&value))
        },
        CellSetter::ShrinkToFit => {
            assign!(change.shrink_to_fit, "alignment.shrinkToFit", flag(&value))
        },
        CellSetter::BorderLeft => {
            assign!(
                change.border_left,
                "border.left",
                style::border(token(&value))
            )
        },
        CellSetter::BorderRight => {
            assign!(
                change.border_right,
                "border.right",
                style::border(token(&value))
            )
        },
        CellSetter::BorderTop => assign!(
            change.border_top,
            "border.top",
            style::border(token(&value))
        ),
        CellSetter::BorderBottom => {
            assign!(
                change.border_bottom,
                "border.bottom",
                style::border(token(&value))
            )
        },
        CellSetter::FillPattern => assign!(
            change.fill_pattern,
            "fillPattern",
            token(&value).and_then(style::fill_pattern)
        ),
        CellSetter::Fill => {
            assign!(change.fill_foreground, "fill", style::rgb(value));
            // A bare fill color is a solid fill, as in the XLSX adapter.
            if change.fill_pattern.is_none() {
                change.fill_pattern = Some(litchi_xls::FillPattern::Solid);
            }
        },
        CellSetter::FillBg => assign!(change.fill_background, "fillBg", style::rgb(value)),
        CellSetter::Value | CellSetter::Clear | CellSetter::Formula | CellSetter::Reference => {},
    }
    Ok(())
}

fn native_scalar(value: Scalar<'_>) -> Result<NativeValue> {
    match value {
        Scalar::Bool(value) => Ok(NativeValue::Boolean(value)),
        Scalar::Text(value) => {
            validate_cell_text(value)?;
            Ok(NativeValue::Text(value.to_string()))
        },
        Scalar::Int(value) => {
            let number = value as f64;
            if number.is_finite() && number as i128 == i128::from(value) {
                Ok(NativeValue::Number(number))
            } else {
                Err(invalid_scalar())
            }
        },
        Scalar::Number(value) if valid_number(value) => Ok(NativeValue::Number(value)),
        Scalar::Number(_) => Err(invalid_scalar()),
        Scalar::Token(_) | Scalar::Length(_) | Scalar::Color(_) | Scalar::List(_) => {
            Err(invalid_scalar())
        },
    }
}

fn stage_cell_value(
    assignment: &mut CellAssignment,
    staged_bytes: &mut usize,
    value: NativeValue,
    limits: &SemanticLimits,
) -> Result<()> {
    if !matches!(assignment, CellAssignment::Noop) {
        return Err(duplicate_cell_property("value"));
    }
    *staged_bytes = staged_bytes
        .checked_add(native_value_bytes(&value))
        .ok_or_else(|| staged_limit(usize::MAX, limits.max_staged_bytes()))?;
    *assignment = CellAssignment::Value(value);
    Ok(())
}

fn valid_number(value: f64) -> bool {
    value.is_normal() || value.to_bits() == 0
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
    if value
        .chars()
        .any(|character| !is_xml_10_character(character))
    {
        return Err(invalid_scalar());
    }
    Ok(())
}

const fn is_xml_10_character(character: char) -> bool {
    matches!(character, '\u{9}' | '\u{a}' | '\u{d}')
        || (character >= '\u{20}' && character <= '\u{d7ff}')
        || (character >= '\u{e000}' && character <= '\u{fffd}')
        || (character >= '\u{10000}' && character <= '\u{10ffff}')
}

fn native_value_bytes(value: &NativeValue) -> usize {
    match value {
        NativeValue::Text(value) => value.len(),
        _ => 8,
    }
}

fn resolve_sheet_targets(
    file: &Xls,
    target: &TargetArg<'_>,
    limits: &SemanticLimits,
) -> Result<Vec<usize>> {
    let mut positions = Vec::new();
    let mut seen = HashSet::new();
    if let Some(path) = target.path() {
        let node = crate::path::resolve::get(&Nav::new(file), path)?;
        append_sheet(&mut positions, &mut seen, node, limits)?;
    } else if let Some(query) = target.query() {
        let walk = crate::query::run(Nav::new(file), query)?;
        if !walk.plan().diagnostics().is_empty() {
            return Err(invalid_query());
        }
        for node in walk.write_targets(Code::UnsupportedElement) {
            append_sheet(&mut positions, &mut seen, node?, limits)?;
        }
    } else {
        return Err(empty_target());
    }
    file.check_source()?;
    Ok(positions)
}

fn append_sheet(
    positions: &mut Vec<usize>,
    seen: &mut HashSet<usize>,
    node: Node<'_>,
    limits: &SemanticLimits,
) -> Result<()> {
    if node.element() != Kind::Sheet {
        return Err(Error::new(
            Code::UnsupportedElement,
            "an XLS worksheet write target must be a sheet",
        )
        .with_format(FileFormat::Xls));
    }
    let position = node.sheet_position();
    if seen.contains(&position) {
        return Ok(());
    }
    let count = positions
        .len()
        .checked_add(1)
        .ok_or_else(|| expanded_limit(usize::MAX, limits.max_expanded_targets()))?;
    if count > limits.max_expanded_targets() {
        return Err(expanded_limit(count, limits.max_expanded_targets()));
    }
    positions
        .try_reserve(1)
        .map_err(|_| allocation("XLS worksheet targets"))?;
    seen.try_reserve(1)
        .map_err(|_| allocation("XLS worksheet target identities"))?;
    seen.insert(position);
    positions.push(position);
    Ok(())
}

fn resolve_cell_targets(
    file: &Xls,
    target: &TargetArg<'_>,
    limits: &SemanticLimits,
) -> Result<Vec<CellTarget>> {
    let mut targets = Vec::new();
    let mut seen = HashSet::new();
    let mut non_cell = false;
    if let Some(path) = target.path() {
        let node = crate::path::resolve::get(&Nav::new(file), path)?;
        append_cell_node(&mut targets, &mut seen, &mut non_cell, node, limits)?;
    } else if let Some(query) = target.query() {
        let walk = crate::query::run(Nav::new(file), query)?;
        if !walk.plan().diagnostics().is_empty() {
            return Err(invalid_query());
        }
        for node in walk.write_targets(Code::UnsupportedElement) {
            append_cell_node(&mut targets, &mut seen, &mut non_cell, node?, limits)?;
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
    resolve_cell_targets(file, target, limits).map_err(|error| {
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
            let (present, formula) = cell_state_facts(node.cell_state()?);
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
                    let (present, formula) = range
                        .grid
                        .record((row, column))
                        .map_or((false, false), |cell| (true, cell.formula));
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

fn mixed_view_properties() -> Error {
    Error::new(
        Code::InvalidArgument,
        "set worksheet settings separately from the name or tab visibility",
    )
    .with_format(FileFormat::Xls)
}

fn duplicate_sheet_property() -> Error {
    Error::new(
        Code::InvalidArgument,
        "the same XLS sheet property was supplied more than once",
    )
    .with_format(FileFormat::Xls)
    .with_property_wire("name")
}

/// Excel's formula-text bound (8,192 characters); the BIFF8 token bound is
/// checked by the native tokenizer.
const MAX_FORMULA_UNITS: usize = 8_192;

fn invalid_formula() -> Error {
    Error::new(
        Code::InvalidValue,
        "an XLS formula requires nonempty expression text without a leading '='",
    )
    .with_format(FileFormat::Xls)
    .with_property_wire("formula")
}

/// Map a native format refusal: a color outside the workbook palette is an
/// invalid value for this workbook.
fn format_error(error: litchi_xls::package::edit::Error, change: &CellAppearance) -> Error {
    use litchi_xls::package::edit::Error as Native;
    match &error {
        Native::CellValues(litchi_xls::Error::UnsupportedFeature(reason))
            if reason.contains("palette") =>
        {
            fill_palette_error()
        },
        Native::CellValues(litchi_xls::Error::UnsupportedFeature(reason))
            if reason.contains("protection") =>
        {
            let property = if change.format.locked.is_some() {
                "protection.locked"
            } else {
                "protection.hidden"
            };
            let message = if reason.contains("extended XF") {
                "cannot change protection on an XLS cell with an extended format".to_owned()
            } else {
                reason.clone()
            };
            Error::new(Code::UnsupportedCapability, message)
                .with_property_wire(property)
                .with_format(FileFormat::Xls)
                .with_suggestion(
                    "change the cell protection in Excel or use a cell with a standard format",
                )
        },
        _ => native_edit_error(error),
    }
}

pub(super) fn fill_palette_error() -> Error {
    Error::new(
        Code::InvalidValue,
        "the XLS fill color is not an entry of the workbook palette",
    )
    .with_format(FileFormat::Xls)
    .with_property_wire("fill")
    .with_suggestion("use one of the workbook's 56 palette colors")
}

/// Map a native formula refusal: an expression the BIFF8 tokenizer cannot
/// encode is an invalid value, not a corrupt workbook.
fn formula_error(error: litchi_xls::package::edit::Error) -> Error {
    use litchi_xls::package::edit::Error as Native;
    match &error {
        Native::CellValues(
            litchi_xls::Error::InvalidFormula(_)
            | litchi_xls::Error::InvalidCellReference(_)
            | litchi_xls::Error::InvalidData(_),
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

fn snapshot_limit(observed: usize, maximum: usize) -> Error {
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
