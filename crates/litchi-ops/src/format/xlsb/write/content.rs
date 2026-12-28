//! The `type` and `runs` of a cell write.

use super::cell::{admit_cell_properties, invalid_cell_value, validate_cell_text};
use super::{CellAssignments, NativeCellEdit, NativeFormat, NativeScalar, Reference, native_error};
use crate::error::{Code, Error, Result};
use crate::format::workbook::cell_type::{self as rules, CellType};
use crate::format::workbook::runs::{RUN_WRITE_TABLE, parse_json};
use crate::props::Props;
use crate::registry::Operation;
use crate::transaction::SemanticLimits;
use litchi_core::FileFormat;
use litchi_xlsb::cell_values::CellError;

/// The `runs` value as rich text.
pub(super) fn parse_runs(text: &str, limits: &SemanticLimits) -> Result<NativeScalar> {
    let mut runs = Vec::new();
    let mut unsupported = None;
    let parsed = parse_json(text, "runs", FileFormat::Xlsb, &mut |props| {
        let mut text = None;
        let mut font = Props::new();
        let mut seen = [false; 10];
        for (key, value) in props.iter() {
            let (index, entry) = RUN_WRITE_TABLE
                .resolve(key.as_str())
                .map_err(|error| error.with_property_wire(key.as_str().to_owned()))?;
            if std::mem::replace(&mut seen[index], true) {
                return Err(super::cell::duplicate_cell_property(entry.spec.name));
            }
            if entry.spec.name != "text" {
                entry.prepare(Operation::Set, value, |_, _| Ok(()))?;
                // The cell font has the same names.
                font.push(crate::Key::wire(entry.spec.name), value.reborrow());
            } else {
                text = value.as_text().filter(|text| !text.is_empty());
                if text.is_none() {
                    return Err(invalid_cell_value("text", "a run needs text"));
                }
            }
        }
        let Some(text) = text else {
            return Err(invalid_cell_value("text", "a run needs text"));
        };
        let format = if font.is_empty() {
            NativeFormat::default()
        } else {
            match admit_cell_properties(&font, limits) {
                Ok(assignments) => assignments.format,
                Err(error) => {
                    // XLSB cannot hold every value of the shared run keys.
                    if error.code() != Code::InvalidArgument {
                        let key = error.property_wire().unwrap_or("runs");
                        let key = match key.strip_prefix("font.") {
                            Some("name") => "font",
                            Some(key) => key,
                            None => key,
                        };
                        unsupported = Some(format!(
                            "the cell text was not set, because XLSB cannot store `{}` of run {}: {}",
                            key,
                            runs.len() + 1,
                            error.message()
                        ));
                    }
                    return Err(error);
                },
            }
        };
        runs.push((text.to_owned(), format));
        Ok(())
    });
    if let Some(message) = unsupported {
        return Err(Error::new(Code::UnsupportedProperty, message)
            .with_property_wire("runs")
            .with_format(FileFormat::Xlsb));
    }
    parsed?;
    let joined: String = runs.iter().map(|(text, _)| text.as_str()).collect();
    validate_cell_text(&joined).map_err(|error| error.with_property_wire("runs"))?;
    Ok(NativeScalar::Rich(runs))
}

/// Combine `type` and `runs` with the value, as in XLSX.
pub(super) fn combine(
    assignments: &mut CellAssignments,
    cell_type: Option<CellType>,
    runs: Option<NativeScalar>,
) -> Result<()> {
    let conflict = |message| {
        Error::new(Code::InvalidArgument, message)
            .with_property_wire("type")
            .with_format(FileFormat::Xlsb)
    };
    if runs.is_some() {
        if !matches!(cell_type, None | Some(CellType::RichText)) {
            return Err(conflict(rules::RUNS_TYPE));
        }
        if assignments.value.is_some() || assignments.formula.is_some() {
            return Err(conflict(rules::RUNS_VALUE));
        }
        assignments.value = runs;
        return Ok(());
    }
    let Some(cell_type) = cell_type else {
        return Ok(());
    };
    if assignments.formula.is_some() {
        return Err(conflict(rules::NOT_FORMULA));
    }
    match assignments.value.take() {
        None if cell_type == CellType::RichText => {
            return Err(Error::new(Code::MissingProperty, rules::NEEDS_RUNS)
                .with_property_wire("runs")
                .with_format(FileFormat::Xlsb));
        },
        None => assignments.retype = Some(cell_type),
        Some(NativeScalar::Blank) => return Err(conflict(rules::NOT_CLEAR)),
        Some(value) => assignments.value = Some(typed(value, cell_type)?),
    }
    Ok(())
}

/// The stored value of a cell as `cell_type`; `None` for a cell without one.
pub(super) fn retype(
    edit: &mut NativeCellEdit,
    reference: Reference,
    cell_type: CellType,
) -> Result<Option<NativeScalar>> {
    match edit.scalar(reference).map_err(native_error)? {
        Some(NativeScalar::Blank) => Ok(None),
        Some(value) => typed(value, cell_type).map(Some),
        None => Err(Error::new(Code::InvalidArgument, rules::STORED_FORMULA)
            .with_property_wire("type")
            .with_format(FileFormat::Xlsb)),
    }
}

/// `value` stored as `cell_type`.
fn typed(value: NativeScalar, cell_type: CellType) -> Result<NativeScalar> {
    use NativeScalar::{Boolean, Error as Fault, Number, Text};
    let refused = |message| invalid_cell_value("type", message);
    let spelled = |value, message| match value {
        Text(text) => Ok(text),
        Number(number) => Ok(number.to_string()),
        Boolean(on) => Ok(if on { "TRUE" } else { "FALSE" }.to_owned()),
        _ => Err(refused(message)),
    };
    Ok(match cell_type {
        CellType::String => Text(spelled(value, rules::ERROR_TEXT)?),
        CellType::RichText => {
            let text = spelled(value, rules::ERROR_RUNS)?;
            if text.is_empty() {
                Text(text)
            } else {
                NativeScalar::Rich(vec![(text, NativeFormat::default())])
            }
        },
        CellType::Number => match value {
            Number(_) => value,
            Text(text) => Number(number(&text).ok_or_else(|| refused(rules::NUMBER))?),
            _ => return Err(refused(rules::NUMBER)),
        },
        CellType::Boolean => Boolean(
            match value {
                Boolean(on) => Some(on),
                Text(text) => rules::boolean(&text),
                Number(1.0) => Some(true),
                Number(0.0) => Some(false),
                _ => None,
            }
            .ok_or_else(|| refused(rules::BOOLEAN))?,
        ),
        // A date is a number that a number format shows as one.
        CellType::Date => match value {
            Number(_) => value,
            Text(text) => match number(&text) {
                Some(serial) => Number(serial),
                None => {
                    return Err(Error::new(
                        Code::UnsupportedProperty,
                        "XLSB stores a date as its serial number, not as ISO 8601 text",
                    )
                    .with_property_wire("type")
                    .with_format(FileFormat::Xlsb)
                    .with_suggestion("set the serial number and a date `numberformat`"));
                },
            },
            _ => return Err(refused(rules::DATE)),
        },
        CellType::Error => match value {
            Fault(_) => value,
            Text(text) => {
                let text = text.trim();
                Fault(
                    (0..=0x2B)
                        .filter_map(|code| CellError::from_code(code).ok())
                        .find(|error| error.as_str() == text)
                        .ok_or_else(|| refused(rules::ERROR_NAME))?,
                )
            },
            _ => return Err(refused(rules::ERROR)),
        },
    })
}

/// The number a text spells in decimal or scientific notation.
fn number(text: &str) -> Option<f64> {
    let text = text.trim();
    if !crate::import::number_syntax(text) {
        return None;
    }
    crate::import::workbook_number(text.parse().ok()?)
}

/// Name a refused `type` or `runs` as the caller spelled it.
pub(super) fn spelled(error: Error, props: &Props<'_>) -> Error {
    let key = props.iter().map(|(key, _)| key.as_str()).find(|key| {
        ["type", "runs"]
            .iter()
            .any(|name| error.property_wire() == Some(name) && key.eq_ignore_ascii_case(name))
    });
    match key {
        Some(key) => error.with_property_wire(key.to_owned()),
        None => error,
    }
}

/// A format given alongside the value overrides the cell's stored format.
pub(super) fn text_format(
    assignments: &CellAssignments,
    formats: Option<&(&litchi_xlsb::Workbook, litchi_xlsb::sheet::Grid)>,
    at: Reference,
) -> bool {
    if let Some(code) = &assignments.format.number_format {
        return code == "@";
    }
    let Some((book, grid)) = formats else {
        return false;
    };
    let Some(xf) = grid
        .worksheet()
        .get_cell(at.row(), at.column())
        .and_then(|cell| book.style_for_cell(cell))
    else {
        return false;
    };
    crate::view::sheet::display::xlsb(xf.num_fmt_id, book.styles().get_num_fmt(xf.num_fmt_id))
        == "@"
}
