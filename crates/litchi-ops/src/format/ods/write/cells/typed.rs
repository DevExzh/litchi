//! ODF scalar values and the display text stored alongside them.

use super::{
    Cell, CellAssignments, CellType, CellValue, Code, FormatKey, Ods, Result, Scalar, Value,
    cell_type, cell_value, refusal,
};

impl CellAssignments {
    pub(super) fn as_number(&self, number: f64) -> Self {
        let text = match &self.value {
            Some(Some((_, token))) if crate::import::canonical_number(token) => token.clone(),
            _ => number.to_string(),
        };
        Self {
            value: Some(Some((CellValue::Number(number), text))),
            number: None,
            ..self.clone()
        }
    }
}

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
    let direct = match &assignments.style {
        Some(name) => name.as_deref(),
        None => cell.and_then(|cell| cell.style_name.as_deref()),
    };
    let style = match direct {
        Some(name) => Some(name),
        None => file.default_cell_style(sheet, row, column)?,
    };
    Ok(style.and_then(|name| file.cell_formats(name)?.number_format(name)) == Some("@"))
}

pub(super) fn convert(value: &CellValue, kind: CellType) -> Result<(CellValue, String)> {
    use CellValue::{Boolean, Date, Number, Text};
    let invalid =
        |message: &'static str| refusal(Code::InvalidValue, message).with_property_wire("type");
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
        (CellType::Date, Text(s) | Date(s)) if crate::import::date(s.trim()).is_some() => {
            let iso = s.trim().replace(' ', "T");
            return Ok((Date(iso.clone()), iso));
        },
        (CellType::Date, _) => return Err(invalid(cell_type::DATE)),
        _ => unreachable!("unsupported type rejected during admission"),
    };
    cell_value(scalar)
}
