//! ODF scalar values and the display text stored alongside them.

use super::{
    Cell, CellAssignments, CellType, CellValue, Code, FormatKey, Ods, Result, Scalar, Value,
    cell_type, cell_value, refusal,
};
use crate::format::workbook::date::{self, DateFormat};

pub(super) fn requested_text(assignments: &CellAssignments) -> Option<bool> {
    assignments
        .format
        .iter()
        .find_map(|(key, _, value)| match (key, value) {
            (FormatKey::NumberFormat, Value::Text(code)) => Some(code == "@"),
            _ => None,
        })
}

pub(super) fn is_text(
    file: &Ods,
    assignments: &CellAssignments,
    cell: Option<&Cell>,
    sheet: u32,
    row: u32,
    column: u32,
) -> Result<bool> {
    let style = base(file, assignments, cell, sheet, row, column)?;
    Ok(style.and_then(|name| file.cell_formats(name)?.number_format(name)) == Some("@"))
}

pub(super) fn base<'a>(
    file: &'a Ods,
    assignments: &'a CellAssignments,
    cell: Option<&'a Cell>,
    sheet: u32,
    row: u32,
    column: u32,
) -> Result<Option<&'a str>> {
    let direct = match &assignments.style {
        Some(name) => name.as_deref(),
        None => cell.and_then(|cell| cell.style_name.as_deref()),
    };
    match direct {
        Some(name) => Ok(Some(name)),
        None => file.default_cell_style(sheet, row, column),
    }
}

pub(super) fn convert(value: &CellValue, kind: CellType) -> Result<(CellValue, String)> {
    use CellValue::{Boolean, Currency, Date, Number, Percentage, Text};
    let invalid =
        |message: &'static str| refusal(Code::InvalidValue, message).with_property_wire("type");
    // Currency and percentage cells store the amount separately from the display text.
    let amount;
    let value = match value {
        Currency { value, .. } | Percentage(value) => {
            amount = Number(*value);
            &amount
        },
        _ => value,
    };
    let scalar = match (kind, value) {
        (CellType::String, Text(s) | Date(s) | CellValue::Time(s)) => Scalar::Text(s),
        (CellType::String, Boolean(on)) => Scalar::Text(if *on { "TRUE" } else { "FALSE" }),
        (CellType::String, Number(n)) => return cell_value(Scalar::Text(&n.to_string())),
        (CellType::String, _) => return Err(invalid("the cell has no string representation")),
        (CellType::Boolean, Boolean(b)) => Scalar::Bool(*b),
        (CellType::Boolean, Number(n)) if matches!(n, 1.0 | 0.0) => Scalar::Bool(*n == 1.0),
        (CellType::Boolean, Text(s)) => {
            Scalar::Bool(cell_type::boolean(s).ok_or_else(|| invalid(cell_type::BOOLEAN))?)
        },
        (CellType::Boolean, _) => return Err(invalid(cell_type::BOOLEAN)),
        (CellType::Number, Number(n)) => Scalar::Number(*n),
        (CellType::Number, Text(s)) => Scalar::Number(
            s.trim()
                .parse()
                .ok()
                .and_then(crate::import::workbook_number)
                .ok_or_else(|| invalid(cell_type::NUMBER))?,
        ),
        (CellType::Number, _) => return Err(invalid(cell_type::NUMBER)),
        (CellType::Date, Text(s) | Date(s)) => {
            let iso = date::input(s, "type")?;
            let (kind, _, _) = date::parse(&iso).ok_or_else(|| invalid(cell_type::DATE))?;
            if kind == DateFormat::Time {
                let duration = date::duration(&iso);
                return Ok((CellValue::Time(duration), iso.into_owned()));
            }
            let iso = iso.into_owned();
            return Ok((Date(iso.clone()), iso));
        },
        (CellType::Date, _) => return Err(invalid(cell_type::DATE)),
        _ => unreachable!("unsupported type rejected during admission"),
    };
    cell_value(scalar)
}

pub(super) fn check_format(code: &str) -> Result<()> {
    if litchi_ods::advanced::CellFormats::supports_number_format(code) {
        return Ok(());
    }
    let fields = code.split(';').count();
    let valid = fields <= 4
        && (fields == 1 || fields == 4 || !code.contains('@'))
        && (code.contains(['0', '#', '?', '@'])
            || code.eq_ignore_ascii_case("General")
            || ["yy", "mm", "dd", "hh", "ss"]
                .iter()
                .any(|&part| code.to_ascii_lowercase().contains(part)));
    Err(refusal(
        if valid {
            Code::UnsupportedProperty
        } else {
            Code::InvalidValue
        },
        "unsupported ODS number format. Use a simple numeric, date or time code",
    ))
}
