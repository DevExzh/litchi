//! Unified XLS row and column structure.
//!
//! Use a semantic axis edit when a reverse shift can restore the workbook.
//! Deleting populated lines and splitting shared formulas need the complete
//! before image kept by the worksheet feature editor.

use litchi_core::selector::{Path, Predicate, Step};
use litchi_core::{FileFormat, Position};
use litchi_xls::cell_values::Selector;
use litchi_xls::sheet_features::edit::CellShift;

use super::spec::Kind;
use super::write::{WriteCommit, finish_commit, native_edit_error};
use super::{Nav, Xls};
use crate::error::{Code, Error, Result};
use crate::new_node::NewNode;
use crate::path::PathArg;
use crate::placement::Placement;
use crate::target::TargetArg;
use crate::transaction::{Error as TransactionError, LimitKind, SemanticLimits};

pub(super) mod columns;
mod insertion;

const BIFF8_ROWS: usize = 65_536;
const BIFF8_COLUMNS: usize = 256;

#[derive(Clone, Copy, PartialEq, Eq)]
enum Axis {
    Row,
    Column,
}

impl Axis {
    fn of(kind: &str) -> Option<Self> {
        if kind.eq_ignore_ascii_case("row") {
            Some(Self::Row)
        } else if kind.eq_ignore_ascii_case("col") || kind.eq_ignore_ascii_case("column") {
            Some(Self::Column)
        } else {
            None
        }
    }

    const fn size(self) -> usize {
        match self {
            Self::Row => BIFF8_ROWS,
            Self::Column => BIFF8_COLUMNS,
        }
    }

    const fn kind(self) -> Kind {
        match self {
            Self::Row => Kind::Row,
            Self::Column => Kind::Column,
        }
    }
}

fn refusal(code: Code, message: &'static str) -> Error {
    Error::new(code, message).with_format(FileFormat::Xls)
}

fn admit(limits: &SemanticLimits) -> Result<()> {
    if limits.max_operations() < 1 {
        return Err(Error::from(TransactionError::Limit {
            kind: LimitKind::Operations,
            observed: 1,
            maximum: limits.max_operations(),
        })
        .with_format(FileFormat::Xls));
    }
    Ok(())
}

fn axis_path(sheet: usize, axis: Axis, index: usize) -> Path<'static> {
    let sheet = Step::new("sheet").with(Predicate::Index(Position::new(sheet)));
    let step = match axis {
        Axis::Row => Step::new("row").with(Predicate::Index(Position::new(index))),
        Axis::Column => crate::node::PathStep::column("col", index as u32).to_step(),
    };
    Path::from_steps([sheet, step])
}

/// Resolve a `/sheet/row[N]` or `/sheet/col[X]` path to its zero-based index.
fn resolve_axis(file: &Xls, path: &PathArg<'_>, axis: Axis) -> Result<(usize, usize)> {
    let node = crate::path::resolve::get(&Nav::new(file), path)?;
    if node.element() != axis.kind() {
        return Err(refusal(
            Code::UnsupportedType,
            "the XLS axis placement must name a row or column of the same kind",
        ));
    }
    let number = node
        .number()
        .ok_or_else(|| refusal(Code::InvalidPath, "the XLS axis path has no index"))?;
    Ok((node.sheet_position(), number as usize - 1))
}

/// Insert one row or column; later rows or columns shift by one.
pub(crate) fn add_axis(
    file: &Xls,
    parent: &PathArg<'_>,
    node: &NewNode<'_>,
    limits: &SemanticLimits,
) -> Result<(WriteCommit, Path<'static>)> {
    let Some(axis) = Axis::of(node.kind_name()) else {
        return Err(refusal(
            Code::UnsupportedElement,
            "XLS adds sheet tabs under the workbook and rows or columns under a sheet",
        ));
    };
    file.admit_edit_for_write()?;
    let line = insertion::parse(node, axis)?;
    let parent = crate::path::resolve::get(&Nav::new(file), parent)?;
    if parent.element() != Kind::Sheet {
        return Err(refusal(
            Code::UnsupportedType,
            "an XLS row or column can only be added directly under a sheet",
        ));
    }
    let sheet = parent.sheet_position();
    let index = match node.placement() {
        None | Some(Placement::End) => match line.column {
            Some(col) => col,
            None => insertion::tail(parent.item(), axis)?,
        },
        Some(Placement::Start) => 0,
        Some(Placement::Position(position)) => position.get(),
        Some(Placement::Before(path)) => {
            let (anchor_sheet, index) = resolve_axis(file, path, axis)?;
            same_sheet(sheet, anchor_sheet)?;
            index
        },
        Some(Placement::After(path)) => {
            let (anchor_sheet, index) = resolve_axis(file, path, axis)?;
            same_sheet(sheet, anchor_sheet)?;
            index.saturating_add(1)
        },
        Some(Placement::Into(_, Some(position))) => position.get(),
        Some(Placement::Into(_, None)) => {
            return Err(refusal(
                Code::MissingArgument,
                "XLS row and column insertion requires an explicit position",
            ));
        },
    };
    if line.column.is_some_and(|col| col != index) {
        return Err(refusal(
            Code::InvalidArgument,
            "column name conflicts with insertion index",
        )
        .with_property_wire("name"));
    }
    if index >= axis.size() {
        return Err(refusal(
            Code::OutOfRange,
            "the XLS row or column insertion position is outside the BIFF8 grid",
        ));
    }
    let staged = if node.props().is_empty() {
        1
    } else {
        16 + line.cells * 16
    };
    super::structure::admit(line.cells.max(1), staged, limits)?;
    file.preflight_snapshot_bytes(limits.max_snapshot_bytes(), staged)?;
    let mut commit = file.insert_span(axis, sheet, index, 1, limits)?;
    let moved = !commit.before.same_snapshot(&commit.after);
    if !node.props().is_empty() || !moved || matches!(node.placement(), None | Some(Placement::End))
    {
        commit = insertion::apply(&[line], commit, axis, sheet, index, limits)?;
    }
    Ok((commit, axis_path(sheet, axis, index)))
}

fn axis_error(error: litchi_xls::EditError) -> Error {
    match error {
        litchi_xls::EditError::CellValues(litchi_xls::Error::UnsupportedFeature(reason)) => {
            Error::new(Code::UnsupportedCapability, reason).with_format(FileFormat::Xls)
        },
        other => native_edit_error(other),
    }
}

impl Xls {
    fn insert_span(
        &self,
        axis: Axis,
        sheet: usize,
        index: usize,
        count: usize,
        limits: &SemanticLimits,
    ) -> Result<WriteCommit> {
        let direction = match axis {
            Axis::Row => CellShift::Down,
            Axis::Column => CellShift::Right,
        };
        self.shift_lines(direction, sheet, index, count, limits)
    }

    fn shift_lines(
        &self,
        direction: CellShift,
        sheet: usize,
        index: usize,
        count: usize,
        limits: &SemanticLimits,
    ) -> Result<WriteCommit> {
        let mut edit = self
            .editable_package_with_snapshot_limit(limits.max_snapshot_bytes())?
            .edit()
            .map_err(axis_error)?;
        let native = match direction {
            CellShift::Down => edit.insert_rows(sheet, index as u16, count as u16),
            CellShift::Right => edit.insert_columns(sheet, index as u8, count as u8),
            CellShift::Up => edit.delete_rows(sheet, index as u16, count as u16),
            CellShift::Left => edit.delete_columns(sheet, index as u8, count as u8),
        }
        .and_then(|()| edit.commit());
        match native {
            Ok(commit) => finish_commit(self, commit, count, limits),
            Err(litchi_xls::EditError::CellValues(litchi_xls::Error::Refused(r)))
                if r.kind() == litchi_core::edit::RefusalKind::UnsupportedOperation
                    && r.operation() == "edit cells" =>
            {
                let edit = self.feature_edit(limits.max_snapshot_bytes())?;
                let changed = edit
                    .shift_lines(sheet, index as u16, count as u16, direction)
                    .map_err(|error| match error {
                        litchi_xls::sheet_features::edit::Error::Records(e) => axis_error(e.into()),
                        other => super::feature_write::native(other),
                    })?;
                if !changed.diagnostics().changed() {
                    return Err(refusal(Code::UnsupportedCapability, r.reason()));
                }
                self.publish_features(changed, limits)
            },
            Err(e) => Err(axis_error(e)),
        }
    }
}

fn same_sheet(parent: usize, anchor: usize) -> Result<()> {
    if parent == anchor {
        Ok(())
    } else {
        Err(refusal(
            Code::InvalidArgument,
            "the XLS axis placement names another sheet",
        ))
    }
}

/// Delete one row or column selected by a direct axis path.  Returns
/// `None` when the target is not a row or column path.
pub(crate) fn remove_axis(
    file: &Xls,
    target: &TargetArg<'_>,
    limits: &SemanticLimits,
) -> Result<Option<WriteCommit>> {
    let Some(path) = target.path() else {
        return Ok(None);
    };
    let node = crate::path::resolve::get(&Nav::new(file), path)?;
    let axis = match node.element() {
        Kind::Row => Axis::Row,
        Kind::Column => Axis::Column,
        _ => return Ok(None),
    };
    let index = node
        .number()
        .ok_or_else(|| refusal(Code::InvalidPath, "the XLS axis path has no index"))?
        as usize
        - 1;
    let sheet = node.sheet_position();
    admit(limits)?;
    file.preflight_snapshot_bytes(limits.max_snapshot_bytes(), 1)?;
    let direction = match axis {
        Axis::Row => CellShift::Up,
        Axis::Column => CellShift::Left,
    };
    file.shift_lines(direction, sheet, index, 1, limits)
        .map(Some)
}

/// One resolved layout target.
enum LayoutTarget {
    Row { sheet: usize, row: u16 },
    Column { sheet: usize, column: u8 },
}

/// Admitted row or column layout assignments.
#[derive(Clone, Copy, Debug, Default)]
pub(crate) struct LayoutAssignments {
    /// Row height in twips, or column width in 1/256 character.
    size: Option<u16>,
    reset_height: bool,
    hidden: Option<bool>,
    level: Option<u8>,
    collapsed: Option<bool>,
    autofit: Option<bool>,
}

fn resolve_layout_targets(
    file: &Xls,
    target: &TargetArg<'_>,
    limits: &SemanticLimits,
) -> Result<Option<(Axis, Vec<LayoutTarget>)>> {
    let mut nodes = Vec::new();
    if let Some(path) = target.path() {
        // Only each node's kind, number and sheet are read below, so a path
        // resolves its coordinates without the worksheet grid.
        nodes.push(crate::path::resolve::get(&Nav::coordinates(file), path)?);
    } else if let Some(query) = target.query() {
        let walk = crate::query::run(Nav::new(file), query)?;
        if !walk.plan().diagnostics().is_empty() {
            return Err(refusal(
                Code::InvalidSelector,
                "the mutation selector contains an unsupported predicate",
            ));
        }
        for node in walk.write_targets(Code::UnsupportedElement) {
            let node = node?;
            if nodes.len() >= limits.max_expanded_targets() {
                return Err(Error::from(TransactionError::Limit {
                    kind: LimitKind::ExpandedTargets,
                    observed: nodes.len().checked_add(1).unwrap_or(usize::MAX),
                    maximum: limits.max_expanded_targets(),
                })
                .with_format(FileFormat::Xls));
            }
            nodes.push(node);
        }
    } else {
        return Ok(None);
    }
    let Some(first) = nodes.first() else {
        return Ok(None);
    };
    let axis = match first.element() {
        Kind::Row => Axis::Row,
        Kind::Column => Axis::Column,
        _ => return Ok(None),
    };
    let mut targets = Vec::new();
    for node in nodes {
        if node.element() != axis.kind() {
            return Err(refusal(
                Code::InvalidArgument,
                "an XLS layout selector must match only rows or only columns",
            ));
        }
        let index = node
            .number()
            .and_then(|number| number.checked_sub(1))
            .ok_or_else(|| refusal(Code::InvalidPath, "the XLS axis path has no index"))?;
        let sheet = node.sheet_position();
        targets.push(match axis {
            Axis::Row => LayoutTarget::Row {
                sheet,
                row: u16::try_from(index)
                    .map_err(|_| refusal(Code::OutOfRange, "the XLS row is outside BIFF8"))?,
            },
            Axis::Column => LayoutTarget::Column {
                sheet,
                column: u8::try_from(index)
                    .map_err(|_| refusal(Code::OutOfRange, "the XLS column is outside BIFF8"))?,
            },
        });
    }
    file.check_source()?;
    Ok(Some((axis, targets)))
}

fn admit_layout(axis: Axis, props: &crate::props::Props<'_>) -> Result<LayoutAssignments> {
    use super::spec::{COLUMN_WRITE_TABLE, LayoutSetter, ROW_WRITE_TABLE};
    use crate::registry::Operation;
    use crate::value::Scalar;

    let mut assignments = LayoutAssignments::default();
    let table = match axis {
        Axis::Row => &ROW_WRITE_TABLE,
        Axis::Column => &COLUMN_WRITE_TABLE,
    };
    let mut seen = [false; 4];
    for (key, value) in props.iter() {
        let with_key = |error: Error| {
            error
                .with_format(FileFormat::Xls)
                .with_property_wire(key.as_str().to_owned())
        };
        if axis == Axis::Column
            && key
                .as_str()
                .eq_ignore_ascii_case(super::spec::AUTOFIT.spec.name)
        {
            super::spec::AUTOFIT
                .prepare(Operation::Set, value, |(), value| {
                    let Some(Scalar::Bool(fit)) = value else {
                        return Err(refusal(Code::InvalidValue, "autofit needs a boolean"));
                    };
                    if assignments.autofit.replace(fit).is_some() {
                        return Err(refusal(Code::InvalidArgument, "autofit was assigned twice"));
                    }
                    Ok(())
                })
                .map_err(with_key)?;
            continue;
        }
        let (index, entry) = table.resolve(key.as_str()).map_err(with_key)?;
        let mut entry = *entry;
        entry.clear = index >= 2 || axis == Axis::Row && index == 0;
        let value = if axis == Axis::Row
            && index == 0
            && value
                .as_text()
                .is_some_and(|s| s.eq_ignore_ascii_case("auto") || s.eq_ignore_ascii_case("null"))
        {
            &crate::PropValue::Null
        } else {
            value
        };
        entry
            .prepare(Operation::Set, value, |setter, value| {
                if seen[index] {
                    return Err(refusal(
                        Code::InvalidArgument,
                        "the same XLS layout property was supplied more than once",
                    ));
                }
                seen[index] = true;
                match (setter, value) {
                    (LayoutSetter::Size, None) if axis == Axis::Row => {
                        assignments.reset_height = true
                    },
                    (LayoutSetter::Size, Some(Scalar::Length(length))) => {
                        let twips = (length.points() * 20.0).round();
                        if !(2.0..=8_180.0).contains(&twips) {
                            return Err(refusal(
                                Code::InvalidValue,
                                "an XLS row height must be between 0.1 and 409 points",
                            ));
                        }
                        assignments.size = Some(twips as u16);
                    },
                    (LayoutSetter::Size, Some(Scalar::Number(width))) => {
                        assignments.size = Some((width * 256.0).round() as u16);
                    },
                    (LayoutSetter::Size, Some(Scalar::Int(width)))
                        if (0..=255).contains(&width) =>
                    {
                        assignments.size = Some((width * 256) as u16);
                    },
                    (LayoutSetter::Hidden, Some(Scalar::Bool(hidden))) => {
                        assignments.hidden = Some(hidden);
                    },
                    (LayoutSetter::Outline, Some(Scalar::Int(level))) => {
                        assignments.level = Some(level as u8);
                    },
                    (LayoutSetter::Outline, None) => assignments.level = Some(0),
                    (LayoutSetter::Collapsed, Some(Scalar::Bool(value))) => {
                        assignments.collapsed = Some(value);
                    },
                    (LayoutSetter::Collapsed, None) => assignments.collapsed = Some(false),
                    _ => return Err(refusal(Code::InvalidValue, "invalid XLS layout value")),
                }
                Ok(())
            })
            .map_err(with_key)?;
    }
    if axis == Axis::Row
        && assignments.hidden == Some(false)
        && assignments
            .size
            .is_some_and(|n| n < litchi_xls::cell_values::MIN_VISIBLE_ROW_TWIPS)
        && let Some((key, _)) = props
            .iter()
            .find(|(key, _)| key.eq_ignore_ascii_case("height"))
    {
        return Err(refusal(
            Code::UnsupportedProperty,
            "Excel hides rows shorter than 0.7 points",
        )
        .with_property_wire(key.as_str()));
    }
    if assignments.autofit == Some(true) && assignments.size.is_some() {
        return Err(refusal(
            Code::InvalidArgument,
            "choose either width or autofit",
        ));
    }
    Ok(assignments)
}

/// Estimate the widths of requested columns in one sparse walk per sheet.
/// Use the longest line of the displayed value or formatted formula cache.
fn fitted_widths(
    file: &Xls,
    sheet: usize,
    targets: &[LayoutTarget],
) -> Result<[u16; BIFF8_COLUMNS]> {
    use crate::format::workbook::autofit::line_width;
    use litchi_core::sheet::Cell as _;
    use litchi_xls::worksheet::StoredCellView;

    let handle = super::owner::SheetHandle::at(file, sheet)?
        .ok_or_else(|| refusal(Code::InvalidPath, "the XLS worksheet is missing"))?;
    let styles = super::node::styles(file)?.formatting;
    let date_1904 = styles.date_system() == litchi_xls::DateSystem::Excel1904;
    let mut selected = [false; BIFF8_COLUMNS];
    let mut widths = [0; BIFF8_COLUMNS];
    for target in targets {
        if let LayoutTarget::Column {
            sheet: owner,
            column,
        } = target
            && *owner == sheet
        {
            selected[usize::from(*column)] = true;
        }
    }
    for cell in handle.eager_worksheet()?.stored_cell_views() {
        let StoredCellView::Cell(cell) = cell else {
            continue;
        };
        let col = cell.column() as usize;
        if selected.get(col) != Some(&true) || widths[col] == 255 * 256 {
            continue;
        }
        let code = crate::view::sheet::display::xls(styles, cell.xf_index());
        let width = line_width(cell.value(), code, date_1904);
        if width > 0 {
            widths[col] = widths[col].max(((width + 2) * 256) as u16);
        }
    }
    Ok(widths)
}

impl LayoutAssignments {
    pub(super) fn apply_row(
        self,
        edit: &mut litchi_xls::Edit,
        sheet: usize,
        row: u16,
    ) -> Result<bool> {
        let selector = Selector::Position(Position::new(sheet));
        let changed = edit
            .set_row_layout(
                selector,
                row,
                self.size,
                self.hidden,
                self.level,
                self.collapsed,
            )
            .map_err(native_edit_error)?;
        if self.reset_height {
            return Ok(edit
                .reset_row_height(selector, row)
                .map_err(native_edit_error)?
                || changed);
        }
        Ok(changed)
    }
}

/// Admit a row command without reading its grid. The native edit reads
/// the ROW record once at staging and returns the actual change status.
pub(super) fn new_row(
    file: &Xls,
    target: &TargetArg<'_>,
    props: &crate::Props<'_>,
    limits: &SemanticLimits,
) -> Result<Option<(usize, u16, LayoutAssignments)>> {
    if file.signature() != super::Signature::Unsigned || limits.max_staged_bytes() < 16 {
        return Ok(None);
    }
    let Ok(assignments) = admit_layout(Axis::Row, props) else {
        // Preserve ordinary path resolution and refusal precedence.
        return Ok(None);
    };
    if !assignments.reset_height
        && assignments.size.is_none()
        && assignments.hidden != Some(true)
        && assignments.level.unwrap_or(0) == 0
        && assignments.collapsed != Some(true)
    {
        return Ok(None);
    }
    let Some((Axis::Row, targets)) = resolve_layout_targets(file, target, limits)? else {
        return Ok(None);
    };
    let [LayoutTarget::Row { sheet, row }] = targets.as_slice() else {
        return Ok(None);
    };
    Ok(Some((*sheet, *row, assignments)))
}

/// Set sizes, visibility and outlines selected by a row or
/// column path or a homogeneous row/column query.  Returns `None` when the
/// target is not a row or column.
pub(crate) fn set_layout(
    file: &Xls,
    target: &TargetArg<'_>,
    props: &crate::props::Props<'_>,
    limits: &SemanticLimits,
) -> Result<Option<WriteCommit>> {
    let Some((axis, targets)) = resolve_layout_targets(file, target, limits)? else {
        return Ok(None);
    };
    if axis == Axis::Column
        && let Some(format) = columns::admit(props)?
    {
        return columns::set(file, &targets, format, limits).map(Some);
    }
    let assignments = admit_layout(axis, props)?;
    let outline = assignments.level.is_some() || assignments.collapsed.is_some();
    if props.is_empty() || targets.is_empty() {
        let native = file
            .editable_package_with_snapshot_limit(limits.max_snapshot_bytes())?
            .edit()
            .map_err(native_edit_error)?
            .commit()
            .map_err(native_edit_error)?;
        return finish_commit(file, native, 0, limits).map(Some);
    }
    admit(limits)?;
    let staged = targets.len().saturating_mul(16);
    if staged > limits.max_staged_bytes() {
        return Err(Error::from(TransactionError::Limit {
            kind: LimitKind::StagedBytes,
            observed: staged,
            maximum: limits.max_staged_bytes(),
        })
        .with_format(FileFormat::Xls));
    }
    file.preflight_snapshot_bytes(limits.max_snapshot_bytes(), staged)?;
    let mut edit = file
        .editable_package_with_snapshot_limit(limits.max_snapshot_bytes())?
        .edit()
        .map_err(native_edit_error)?;
    let mut fitted = None;
    for target in &targets {
        match *target {
            LayoutTarget::Row { sheet, row } => {
                assignments.apply_row(&mut edit, sheet, row)?;
            },
            LayoutTarget::Column { sheet, column } => {
                let selector = Selector::Position(Position::new(sheet));
                let mut width = assignments.size;
                if assignments.autofit == Some(true) {
                    if !matches!(fitted, Some((owner, _)) if owner == sheet) {
                        fitted = Some((sheet, fitted_widths(file, sheet, &targets)?));
                    }
                    width = fitted
                        .as_ref()
                        .map(|(_, values)| values[usize::from(column)])
                        .filter(|w| *w > 0);
                }
                if let Some(width) = width {
                    edit.set_column_width(selector, column, width)
                        .map_err(native_edit_error)?;
                }
                if let Some(fit) = assignments.autofit {
                    edit.set_column_best_fit(selector, column, fit)
                        .map_err(native_edit_error)?;
                }
                if let Some(hidden) = assignments.hidden {
                    edit.set_column_hidden(selector, column, hidden)
                        .map_err(native_edit_error)?;
                }
                if outline {
                    edit.set_column_outline(
                        selector,
                        column,
                        assignments.level,
                        assignments.collapsed,
                    )
                    .map_err(native_edit_error)?;
                }
            },
        }
    }
    let native = edit.commit().map_err(native_edit_error)?;
    finish_commit(file, native, 1, limits).map(Some)
}

fn dump_number_format(file: &Xls, xf: u16) -> Option<String> {
    number_format(file, xf)
        .map(|v| v.to_string())
        .filter(|code| {
            !code.eq_ignore_ascii_case("General") && litchi_xls::NumberFormat::is_valid_code(code)
        })
}

pub(super) fn number_format(file: &Xls, xf: u16) -> Option<crate::node::Value<'static>> {
    let style = super::node::styles(file).ok()?.resolve(xf);
    super::style::value(&style, super::spec::CellKey::NumberFormat)
}

impl super::Node<'_> {
    /// Send each item with a flag for layout outside populated rows. These
    /// items can be omitted when the complete batch would exceed its budget.
    /// Report omitted empty heights, column layout, array ranges and pivot views,
    /// plus fitted rows that rely on a nonstandard default width.
    pub(crate) fn dump_layout(
        &self,
        index: usize,
        set: &mut dyn FnMut(&str, crate::Props<'static>, bool),
    ) -> Result<[bool; 5]> {
        use crate::value::{Length, LengthStyle};
        use crate::{Key, Props};
        let super::node::Item::Sheet(sheet) = self.item() else {
            return Ok([false; 5]);
        };
        if !sheet.handle.is_grid() {
            return Ok([false; 5]);
        }
        let flags = |hidden: bool, level: u8, collapsed: bool| {
            let mut props = Props::new();
            if hidden {
                props.push(Key::wire("hidden"), true);
            }
            if level > 0 {
                props.push(Key::wire("outlineLevel"), i64::from(level));
            }
            if collapsed {
                props.push(Key::wire("collapsed"), true);
            }
            props
        };
        self.file().finish(|| {
            let worksheet = sheet.handle.eager_worksheet()?;
            let omissions = |heights, columns, fitted| {
                [
                    heights,
                    columns,
                    worksheet.array_formulas().len() != 0,
                    worksheet.source_pivot_table_count() != 0,
                    fitted && worksheet.layout().default_column_width_chars() != 8,
                ]
            };
            let default_height = worksheet.layout().default_row_height_twips();
            // If the heights alone cannot fit, avoid rendering thousands
            // of paths and lengths only to discard them at the end.
            let limit = SemanticLimits::default().max_operations();
            let skip_heights = worksheet.row_layouts().len() >= limit
                && worksheet
                    .row_layouts()
                    .filter(|row| {
                        row.first_cell_column() == row.last_cell_column_exclusive()
                            && row.has_custom_height()
                            && row.height_twips() != default_height
                            && (2..=8180).contains(&row.height_twips())
                            && row.outline_level() == 0
                            && !row.is_collapsed()
                            && !row.is_hidden()
                    })
                    .take(limit)
                    .count()
                    == limit;
            let mut fitted = false;
            for row in worksheet.row_layouts() {
                let mut props = flags(row.is_hidden(), row.outline_level(), row.is_collapsed());
                let height = row.height_twips();
                // A fitted height is an estimate. Replaying it in points
                // would switch off Excel's automatic sizing.
                let populated = row.first_cell_column() < row.last_cell_column_exclusive();
                if !populated && skip_heights && props.is_empty() {
                    continue;
                }
                if row.has_custom_height()
                    && (populated || height != default_height)
                    && (2..=8180).contains(&height)
                {
                    let length = Length::from_twips(i32::from(height)).display(LengthStyle::Points);
                    props.push(Key::wire("height"), length.to_string());
                } else if populated && !row.has_custom_height() && (2..=8180).contains(&height) {
                    fitted = true;
                    props.push(Key::wire("height"), "auto");
                }
                if !props.is_empty() {
                    set(
                        &format!("/sheet[{index}]/row[{}]", u32::from(row.row()) + 1),
                        props,
                        !populated,
                    );
                }
            }
            // Only expand spans that include a setting to replay.
            let default_width = worksheet
                .layout()
                .default_column_width_chars()
                .saturating_mul(256);
            let mut omitted = false;
            let mut has_column_edits = false;
            for span in worksheet.column_layouts() {
                if span.first_column() > u16::from(u8::MAX) {
                    continue;
                }
                if span.outline_level() > 0
                    || span.is_collapsed()
                    || span.is_hidden()
                    || span.is_user_set()
                    || span.width_256ths() != default_width
                    || dump_number_format(self.file(), span.format_index()).is_some()
                {
                    has_column_edits = true;
                    break;
                }
            }
            if !has_column_edits {
                return Ok(omissions(skip_heights, omitted, fitted));
            }
            for column in 0..=u8::MAX {
                let Some(layout) = worksheet.column_layout(column) else {
                    continue;
                };
                let format = dump_number_format(self.file(), layout.format_index());
                let mut props = flags(
                    layout.is_hidden(),
                    layout.outline_level(),
                    layout.is_collapsed(),
                );
                if let Some(code) = format {
                    props.push(Key::wire("numberformat"), code);
                }
                if layout.is_user_set() || layout.width_256ths() != default_width {
                    if layout.width_256ths() <= 255 * 256 {
                        props.push(Key::wire("width"), f64::from(layout.width_256ths()) / 256.0);
                    } else {
                        omitted = true;
                    }
                }
                if props.is_empty() {
                    continue;
                }
                let step = crate::node::PathStep::column("col", u32::from(column));
                set(&format!("/sheet[{index}]/{step}"), props, true);
            }
            Ok(omissions(skip_heights, omitted, fitted))
        })
    }
}
