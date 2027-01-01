//! Insert an XLS cell without overwriting a stored record. The native
//! inventory checks occupancy even for blanks and packed cells.

use litchi_core::selector::{CellRef, Path, Predicate, Step};
use litchi_core::{FileFormat, Position};
use litchi_xls::sheet_features::edit::MergeChange;

use super::super::structure;
use super::{
    CELL_WRITE_TABLE, CellAssignment, CellSetter, Item, NativeValue, Nav, Node, Reference,
    SemanticLimits, WriteCommit, Xls, admit_cell_property, duplicate_cell_property, finish_commit,
    formula_error, native_edit_error,
};
use crate::error::{Code, Error, Result};
use crate::format::workbook::{Label, merge::MergeWord};
use crate::new_node::NewNode;
use crate::path::PathArg;
use crate::placement::Placement;
use crate::props::Props;
use crate::registry::Access;

fn invalid(code: Code, message: &'static str) -> Error {
    Error::new(code, message).with_format(FileFormat::Xls)
}

fn bad_ref() -> Error {
    invalid(Code::InvalidValue, "ref must be one cell in A1:IV65536").with_property_wire("ref")
}

/// A sheet or row without an explicit address selects its first unoccupied
/// column. Resolve against the edit's own snapshot, without building a grid.
fn destination(
    edit: &litchi_xls::Edit,
    parent: &Node<'_>,
    address: Option<CellRef>,
) -> Result<Reference> {
    let (row, column) = match parent.item() {
        Item::Sheet(sheet) if sheet.handle.is_grid() => (None, None),
        Item::Row(row) => (Some(row.index), None),
        Item::Cell(cell) => {
            let (row, column) = cell.at();
            (Some(row), Some(column))
        },
        _ => {
            return Err(invalid(
                Code::UnsupportedType,
                "add a cell under a worksheet, row or cell",
            ));
        },
    };
    if let Some(at) = address
        && (row.is_some_and(|r| r != at.row()) || column.is_some_and(|c| c != at.column()))
    {
        return Err(invalid(
            Code::InvalidArgument,
            "ref disagrees with the cell or row parent",
        )
        .with_property_wire("ref"));
    }
    let row = row.or(address.map(CellRef::row)).unwrap_or(0);
    let column = column.or(address.map(CellRef::column));
    // [MS-XLS] 2.5.209 (Ref8U) restricts column indices to 0 through 255.
    for col in column.unwrap_or(0)..=column.unwrap_or(u32::from(u8::MAX)) {
        let at = Reference::new(row, col).map_err(|_| bad_ref())?;
        if edit
            .source_cell(parent.sheet_position(), at)
            .map_err(native_edit_error)?
            .is_none()
        {
            return Ok(at);
        }
    }
    if column.is_some() {
        return Err(invalid(
            Code::InvalidArgument,
            "use set to change an occupied cell",
        ));
    }
    Err(invalid(Code::OutOfRange, "the row has no free cell"))
}

pub(crate) fn add_cell(
    file: &Xls,
    parent: &PathArg<'_>,
    node: &NewNode<'_>,
    limits: &SemanticLimits,
) -> Result<(WriteCommit, Path<'static>)> {
    file.admit_edit()?;
    if !matches!(node.placement(), None | Some(Placement::End)) {
        return Err(invalid(
            Code::InvalidArgument,
            "use ref or a cell path to place an XLS cell",
        ));
    }
    if node
        .props()
        .iter()
        .any(|(k, _)| k.eq_ignore_ascii_case("shift"))
    {
        return super::shift::insert(file, parent, node, limits);
    }
    let parent = crate::path::resolve::get(&Nav::coordinates(file), parent)?;
    let sheet = parent.sheet_position();
    if super::groups::requested(node.props()) {
        let (commit, at) = super::groups::write(file, &parent, node.props(), true, limits)?;
        return Ok((commit, cell_path(sheet, at)));
    }
    let mut address = None;
    let mut payload = Props::new();
    let mut kind = None;
    let mut links = Props::new();
    let mut format = Props::new();
    let mut fill = None;
    let mut merges = None;
    for (key, value) in node.props().iter() {
        if key.eq_ignore_ascii_case("type") {
            let raw = super::typed::parse(key.as_str(), value)?;
            if kind.replace((key.as_str(), raw)).is_some() {
                return Err(duplicate_cell_property("type"));
            }
            continue;
        }
        if super::super::spec::LINK_TABLE
            .lookup(key.as_str())
            .is_some()
        {
            links.push(key.reborrow(), value.reborrow());
            continue;
        }
        let (_, entry) = CELL_WRITE_TABLE
            .resolve(key.as_str())
            .map_err(|e| e.with_format(FileFormat::Xls))?;
        match entry.access {
            Access::Add(CellSetter::Reference) => {
                if address.is_some() {
                    return Err(duplicate_cell_property("ref"));
                }
                address = Some(
                    CellRef::parse(value.as_text().ok_or_else(bad_ref)?.trim())
                        .ok_or_else(bad_ref)?,
                );
            },
            Access::SetAndAdd(CellSetter::Merge) => {
                if merges.is_some() {
                    return Err(duplicate_cell_property("merge"));
                }
                merges = Some(if super::merges::word(value) == Some(MergeWord::Unmerge) {
                    structure::admit(1, value.as_text().map_or(0, str::len), limits)?;
                    Vec::new()
                } else {
                    super::merges::ranges(value, limits)?
                });
            },
            Access::SetAndAdd(
                CellSetter::Runs | CellSetter::Value | CellSetter::Formula | CellSetter::Clear,
            ) => {
                payload.push(key.reborrow(), value.reborrow());
            },
            // An explicit pattern takes precedence over the default solid
            // pattern of a bare fill, regardless of property order.
            Access::SetAndAdd(CellSetter::Fill) => {
                if fill.replace((key, value)).is_some() {
                    return Err(duplicate_cell_property("fill"));
                }
            },
            Access::SetAndAdd(_) => format.push(key.reborrow(), value.reborrow()),
            _ => {
                return Err(invalid(
                    Code::UnsupportedProperty,
                    "this property cannot be added to an XLS cell",
                )
                .with_property_wire(entry.spec.name));
            },
        }
    }
    if let Some((key, value)) = fill {
        format.push(key.reborrow(), value.reborrow());
    }
    // Excel renders the cell value, even when the HLink has a display
    // string. An explicit payload wins, as it does in SpreadsheetML.
    if payload.is_empty()
        && let Some(label) = links
            .get(crate::Key::wire("display"))
            .and_then(|v| v.as_text())
            .filter(|s| !s.is_empty())
    {
        payload.push(crate::Key::wire("value"), label.to_owned());
    }
    if payload.is_empty()
        && format.is_empty()
        && merges.is_none()
        && links.is_empty()
        && kind.is_none()
    {
        return Err(invalid(
            Code::MissingProperty,
            "add a value, formula or formatting to the cell",
        ));
    }
    let inferred = node.props().cell_number().map(|(number, _)| number);
    let mut payload = admit_cell_property(&payload, limits)?;
    if let Some((key, kind)) = kind {
        super::typed::convert(file, key, kind, &mut payload, &mut format)?;
    }
    let mut format = admit_cell_property(&format, limits)?;
    let staged = payload
        .staged_bytes
        .saturating_add(format.staged_bytes)
        .saturating_add(merges.as_ref().map_or(0, |v| v.len() * 64));
    structure::admit(1, staged, limits)?;
    file.preflight_snapshot_bytes(limits.max_snapshot_bytes(), staged)?;
    let mut edit = file.editable_package()?.edit().map_err(native_edit_error)?;
    let at = destination(&edit, &parent, address)?;
    if matches!(
        kind,
        Some((_, crate::format::workbook::cell_type::CellType::Date))
    ) && node.props().get(crate::Key::wire("numberformat")).is_none()
        && let CellAssignment::Format(change) = &mut format.assignment
    {
        super::typed::inherit(file, sheet, at, change)?;
    }
    if merges.is_some() {
        super::merges::check_anchor(file, sheet, (at.row().into(), at.column().into()))?;
    }
    let mut tables = super::table_cells::Changes::default();
    let mut rich = None;
    match payload.assignment {
        CellAssignment::Runs(runs) => {
            rich = Some(runs);
            edit.insert_cell(sheet, at, NativeValue::Text(String::new()))
                .map_err(native_edit_error)?;
        },
        CellAssignment::Formula(expression) => {
            tables.track(file, sheet, at)?;
            edit.insert_formula(sheet, at, &expression).map_err(|e| {
                let key = node
                    .props()
                    .iter()
                    .find(|(k, _)| k.eq_ignore_ascii_case("formula"))
                    .map_or("formula", |(k, _)| k.as_str());
                formula_error(e).with_property_wire(key)
            })?
        },
        CellAssignment::Value(value) => {
            let text = matches!(&format.assignment, CellAssignment::Format(f) if f.number_format.as_deref() == Some("@"));
            let mut value = inferred
                .filter(|_| !text)
                .map_or(value, NativeValue::Number);
            if let Some(formula) = tables.scalar(file, sheet, at, &mut value)? {
                edit.insert_formula(sheet, at, &formula)
                    .map_err(formula_error)?;
            } else {
                edit.insert_cell(sheet, at, value)
                    .map_err(native_edit_error)?;
            }
        },
        CellAssignment::Retype(_) => {
            return Err(invalid(Code::MissingProperty, "a cell type needs a value")
                .with_property_wire("value"));
        },
        CellAssignment::Clear | CellAssignment::Noop => edit
            .insert_cell(sheet, at, NativeValue::Blank)
            .map_err(native_edit_error)?,
        CellAssignment::Format(_) => unreachable!("formatting was collected separately"),
    }
    let native = edit.commit().map_err(native_edit_error)?;
    let commit = if let Some(runs) = rich {
        let target = litchi_xls::sheet_features::edit::RichCell {
            sheet,
            cell: at,
            runs: &runs.spans,
        };
        let change = if let CellAssignment::Format(change) = &format.assignment {
            Some(change)
        } else {
            None
        };
        super::super::runs::publish(file, native, &[target], change, &runs.key, limits)?
    } else if let CellAssignment::Format(change) = format.assignment {
        super::typed::publish(file, native, &[(sheet, at)], &change, limits)?
    } else {
        finish_commit(file, native, 1, limits)?
    };
    let commit = tables.finish(commit, Some(super::table_cells::key(node.props())), limits)?;
    let commit = if let Some(ranges) = merges {
        super::merges::apply(
            file,
            sheet,
            if ranges.is_empty() {
                MergeChange::Anchor(at.row(), at.column().into())
            } else {
                MergeChange::Add(&ranges)
            },
            Some(commit),
            limits,
        )?
    } else {
        commit
    };
    let commit = if links.is_empty() {
        commit
    } else {
        file.apply_cell_link(sheet, at, &links, Some(commit), limits)?
    };
    Ok((commit, cell_path(sheet, at)))
}

fn cell_path(sheet: usize, at: Reference) -> Path<'static> {
    Path::from_steps([
        Step::new("sheet").with(Predicate::Index(Position::new(sheet))),
        Step::new(
            Label::cell(at.column().into(), at.row().into())
                .as_str()
                .to_owned(),
        ),
    ])
}
