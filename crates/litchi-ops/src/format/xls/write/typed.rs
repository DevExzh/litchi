//! Convert an explicitly typed value before creating the BIFF cell.

use super::super::runs::Runs;
use super::{CellAssignment, CellPlan, Code, Error, NativeValue as V, Result, Xls};
use crate::format::workbook::CELL_TYPE;
use crate::{Key, Props};
use litchi_xls::cell_values::CellError;

pub(super) fn convert(
    file: &Xls,
    key: &str,
    kind: &str,
    payload: &mut CellPlan,
    format: &mut Props<'_>,
) -> Result<()> {
    let invalid = |message| Error::new(Code::InvalidValue, message).with_property_wire(key);
    let conflict = |message| Error::new(Code::InvalidArgument, message).with_property_wire(key);
    let kind = CELL_TYPE
        .parse(kind)
        .map_err(|_| invalid("invalid cell type"))?;
    let value = match std::mem::replace(&mut payload.assignment, CellAssignment::Noop) {
        CellAssignment::Value(value) => value,
        CellAssignment::Runs(runs) if kind == "richtext" => {
            payload.assignment = CellAssignment::Runs(runs);
            return Ok(());
        },
        CellAssignment::Runs(_) => return Err(conflict("runs is valid only with type=richtext")),
        CellAssignment::Noop => {
            return Err(Error::new(Code::MissingProperty, "type needs a cell value")
                .with_property_wire("value"));
        },
        _ => return Err(conflict("type applies to a value")),
    };
    let bad_bool = || invalid("a boolean is true/false, yes/no or 1/0");
    let bad_date = || invalid("a date is an ISO 8601 date or date-time");
    let result = match (kind, value) {
        ("string" | "richtext", v) => {
            let text = match v {
                V::Text(s) => s,
                V::Number(n) => n.to_string(),
                V::Boolean(b) => if b { "TRUE" } else { "FALSE" }.into(),
                _ => return Err(invalid("the value has no text form")),
            };
            if kind == "richtext" {
                payload.assignment = CellAssignment::Runs(Runs {
                    key: key.to_owned(),
                    format: None,
                    spans: vec![(text, Default::default())],
                });
                return Ok(());
            }
            V::Text(text)
        },
        ("number", v @ V::Number(_)) | ("boolean", v @ V::Boolean(_)) => v,
        ("number", V::Text(text)) => {
            let n = text
                .trim()
                .parse::<f64>()
                .ok()
                .filter(|v| v.is_normal() || v.to_bits() == 0)
                .ok_or_else(|| invalid("the value is not a number"))?;
            V::Number(n)
        },
        ("boolean", V::Text(text)) => V::Boolean(match text.trim().to_ascii_lowercase().as_str() {
            "true" | "yes" | "1" => true,
            "false" | "no" | "0" => false,
            _ => return Err(bad_bool()),
        }),
        ("boolean", V::Number(v)) if v == 1.0 || v == 0.0 => V::Boolean(v == 1.0),
        ("boolean", _) => return Err(bad_bool()),
        ("error", V::Text(s)) => {
            let err = litchi_sheet::formula::ErrorValue::from_text(s.trim())
                .and_then(|v| CellError::new(v.code()).ok())
                .ok_or_else(|| invalid("the value is not an error value"))?;
            V::Error(err)
        },
        ("date", v) => {
            let (serial, time) = match v {
                V::Number(n) if n >= 0.0 => (n, n.fract() != 0.0),
                V::Text(text) => {
                    let (days, seconds, time) =
                        crate::import::date(text.trim()).ok_or_else(bad_date)?;
                    let epoch = super::super::node::styles(file)?.formatting.date_system()
                        == litchi_xls::DateSystem::Excel1904;
                    (
                        crate::import::serial(days, seconds, epoch).ok_or_else(bad_date)?,
                        time,
                    )
                },
                _ => return Err(bad_date()),
            };
            if !format
                .iter()
                .any(|(k, _)| k.eq_ignore_ascii_case("numberformat"))
            {
                format.push(
                    Key::wire("numberformat"),
                    if time {
                        "yyyy-mm-dd hh:mm:ss"
                    } else {
                        "yyyy-mm-dd"
                    },
                );
            }
            V::Number(serial)
        },
        _ => return Err(invalid("the value does not match the requested type")),
    };
    payload.staged_bytes = payload
        .staged_bytes
        .saturating_add(super::native_value_bytes(&result));
    payload.assignment = CellAssignment::Value(result);
    Ok(())
}
