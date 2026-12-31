//! A rectangular assignment owns one formula, including when added under a sheet.
use super::super::{feature_write::parse_area, owner::SheetHandle, structure};
use super::{
    CellAssignment, Code, Error, FileFormat, Item, Node, Props, Reference, Result, SemanticLimits,
    WriteCommit, Xls, admit_cell_property, finish_commit, formula_error, native_edit_error, typed,
};
use crate::format::workbook::formula_input;
use litchi_xls::{
    DataTable, DataTableInputCell as Input, DataTableKind, DataTableRange,
    cell_values::FormulaGroup,
    formula_metadata::{Cell, Range},
    sheet_features::Area,
};

pub(super) fn requested(props: &Props<'_>) -> bool {
    props.iter().any(|(k, v)| {
        k.eq_ignore_ascii_case("arrayformula")
            || (k.eq_ignore_ascii_case("formula")
                && v.as_text()
                    .is_some_and(|s| formula_input::table_arguments(s.trim_start()).is_some()))
    })
}

fn table(area: Area, text: &str) -> Option<DataTable> {
    let (row, col) = formula_input::table_arguments(text.trim_start())?
        .strip_suffix(')')?
        .split_once(',')?;
    let input = |s: &str| {
        let at = litchi_sheet::Cell::from_a1(s.trim()).ok()?;
        Input::present(at.row().get(), at.column().get().try_into().ok()?).ok()
    };
    let range = DataTableRange::new(
        area.first_row,
        area.last_row,
        area.first_column as u8,
        area.last_column as u8,
    )
    .ok()?;
    Some(if row.trim().is_empty() {
        DataTable::one_variable(range, false, input(col)?)
    } else if col.trim().is_empty() {
        DataTable::one_variable(range, true, input(row)?)
    } else {
        DataTable::two_variable(range, input(row)?, input(col)?)
    })
}

fn same_table(a: &DataTable, b: &DataTable) -> bool {
    a.range() == b.range()
        && match (a.kind(), b.kind()) {
            (
                DataTableKind::OneVariable { input: x, .. },
                DataTableKind::OneVariable { input: y, .. },
            ) => x == y && a.row_orientation() == b.row_orientation(),
            (x, y) => x == y,
        }
}

pub(crate) fn available(grid: &litchi_xls::Worksheet, area: Area) -> bool {
    !grid
        .merged_cells()
        .iter()
        .any(|r| area.overlaps((*r).into()))
        && !grid.list_objects().iter().any(|t| {
            let r = t.range();
            area.overlaps(Area::new(
                r.first_row(),
                r.first_column(),
                r.last_row(),
                r.last_column(),
            ))
        })
        && !grid.pivot_tables().iter().any(|p| {
            let r = &p.view;
            area.overlaps(Area::new(r.first_row, r.first_col, r.last_row, r.last_col))
        })
}

pub(super) fn write(
    file: &Xls,
    node: &Node<'_>,
    props: &Props<'_>,
    add: bool,
    limits: &SemanticLimits,
) -> Result<(WriteCommit, Reference)> {
    let mut reference = None;
    let mut content = None;
    let mut rest = Props::new();
    for (key, value) in props.iter() {
        if key.eq_ignore_ascii_case("ref") || key.eq_ignore_ascii_case("address") {
            let area = value.as_text().and_then(parse_area).ok_or_else(|| {
                Error::new(Code::InvalidValue, "expected an XLS cell or range")
                    .with_property_wire(key.as_str())
            })?;
            if reference.replace(area).is_some() {
                return Err(super::duplicate_cell_property("ref"));
            }
        } else if key.eq_ignore_ascii_case("arrayformula") || key.eq_ignore_ascii_case("formula") {
            if content.replace((key.as_str(), value)).is_some() {
                return Err(super::duplicate_cell_property("formula"));
            }
        } else if ["clear", "value", "text", "runs", "type", "merge", "shift"]
            .iter()
            .any(|n| key.eq_ignore_ascii_case(n))
        {
            return Err(Error::new(
                Code::InvalidArgument,
                "a formula group cannot be combined with this cell assignment",
            )
            .with_property_wire(key.as_str()));
        } else {
            rest.push(key.reborrow(), value.reborrow());
        }
    }
    let (key, value) = content.ok_or_else(super::invalid_formula)?;
    let err = |code, reason| {
        Error::new(code, reason)
            .with_property_wire(key)
            .with_format(FileFormat::Xls)
    };
    let text = value
        .as_text()
        .map(formula_input::expression)
        .filter(|s| {
            !s.trim().is_empty()
                && !s.starts_with('=')
                && s.encode_utf16().count() <= super::MAX_FORMULA_UNITS
        })
        .ok_or_else(|| super::invalid_formula().with_property_wire(key))?;
    let selected = match node.item() {
        Item::Cell(cell) => {
            let (r, c) = cell.at();
            Some(Area::cell(r as u16, c as u16))
        },
        Item::Range(range) if !add => {
            let (r, c, end, last) = range.rect;
            Some(Area::new(r as u16, c as u16, end as u16, last as u16))
        },
        Item::Sheet(s) if add && s.handle.is_grid() => None,
        Item::Row(row) if add && reference.is_some_and(|r| u32::from(r.first_row) == row.index) => {
            None
        },
        _ => {
            return Err(err(
                Code::InvalidArgument,
                "select one XLS result rectangle",
            ));
        },
    };
    let area = reference
        .or(selected)
        .ok_or_else(|| err(Code::MissingProperty, "supply the result range in ref"))?;
    if selected.is_some_and(|s| s != area && s != Area::cell(area.first_row, area.first_column)) {
        return Err(err(
            Code::InvalidArgument,
            "ref must match the selected range or start at the selected cell",
        ));
    }
    let format = admit_cell_property(&rest, limits)?;
    let appearance = match format.assignment {
        CellAssignment::Format(f) => Some(f),
        CellAssignment::Noop => None,
        _ => {
            return Err(err(
                Code::InvalidArgument,
                "a formula group takes only one content assignment",
            ));
        },
    };
    let count = (usize::from(area.last_row - area.first_row) + 1)
        * (usize::from(area.last_column - area.first_column) + 1);
    let staged = count
        .saturating_mul(format.staged_bytes)
        .saturating_add(text.len());
    structure::admit(count, staged, limits)?;
    file.preflight_snapshot_bytes(limits.max_snapshot_bytes(), staged)?;
    let sheet = node.sheet_position();
    let grid = SheetHandle::at(file, sheet)?
        .ok_or_else(|| err(Code::InvalidPath, "missing worksheet"))?
        .eager_worksheet()?;
    let first = Cell::new(area.first_row, area.first_column as u8);
    let at = Reference::new(first.row().into(), first.col().into())
        .map_err(super::native_value_error)?;
    let anchor = grid.get_cell(first.row().into(), first.col().into());
    let (group, same) = if key.eq_ignore_ascii_case("arrayformula") {
        let range = Range::new(first, Cell::new(area.last_row, area.last_column as u8))
            .map_err(super::native_value_error)?;
        let same = anchor.is_some_and(|cell| {
            cell.array_formula().is_some_and(|a| a.range() == range)
                && cell.display_formula() == Some(text)
        });
        (FormulaGroup::Array(range, text), same)
    } else {
        if area.first_row == 0 || area.first_column == 0 {
            return Err(err(
                Code::UnsupportedProperty,
                "leave a row above and a column to the left for the data table headings",
            ));
        }
        let t = table(area, text).ok_or_else(|| {
            err(
                Code::InvalidValue,
                "use TABLE(row input,column input) with local addresses",
            )
        })?;
        (
            FormulaGroup::Table(t),
            grid.data_tables().iter().any(|old| same_table(old, &t)),
        )
    };
    if !same && !available(grid, area) {
        return Err(err(
            Code::UnsupportedProperty,
            "place the result range outside merged cells, worksheet tables and pivot tables",
        ));
    }
    let mut cells = Vec::new();
    if add || appearance.is_some() {
        for r in area.first_row..=area.last_row {
            for c in area.first_column..=area.last_column {
                if add && grid.get_cell(r.into(), c.into()).is_some() {
                    return Err(err(
                        Code::InvalidArgument,
                        "use set to change occupied cells",
                    ));
                }
                if appearance.is_some() {
                    cells.push((
                        sheet,
                        Reference::new(r.into(), c.into()).map_err(super::native_value_error)?,
                    ));
                }
            }
        }
    }
    let mut edit = file
        .editable_package_for_write_with_snapshot_limit(limits.max_snapshot_bytes())?
        .edit()
        .map_err(native_edit_error)?;
    let failure = |error| formula_error(error).with_property_wire(key);
    if !same {
        edit.set_formula_group(sheet, group).map_err(failure)?;
    }
    let native = edit.commit().map_err(failure)?;
    let commit = if let Some(f) = appearance {
        typed::publish(file, native, &cells, &f, limits)?
    } else {
        finish_commit(file, native, 1, limits)?
    };
    Ok((commit, at))
}
