//! Convert an explicitly typed value before creating the BIFF cell.

use super::super::runs::Runs;
use super::{CellAssignment, CellPlan, Code, Error, NativeValue as V, Result, Xls};
use crate::format::workbook::cell_type::{self as types, CellType};
use crate::value::Scalar;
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
    let token = types::CELL_TYPE
        .parse(kind)
        .map_err(|_| invalid(types::UNKNOWN))?;
    let kind = CellType::of(Some(Scalar::Token(token))).ok_or_else(|| invalid(types::UNKNOWN))?;
    let value = match std::mem::replace(&mut payload.assignment, CellAssignment::Noop) {
        CellAssignment::Value(value) => value,
        CellAssignment::Runs(runs) if kind == CellType::RichText => {
            payload.assignment = CellAssignment::Runs(runs);
            return Ok(());
        },
        CellAssignment::Runs(_) => return Err(conflict(types::RUNS_TYPE)),
        CellAssignment::Noop if kind == CellType::RichText => {
            return Err(
                Error::new(Code::MissingProperty, types::NEEDS_RUNS).with_property_wire("runs")
            );
        },
        CellAssignment::Noop => {
            return Err(Error::new(Code::MissingProperty, "type needs a cell value")
                .with_property_wire("value"));
        },
        CellAssignment::Formula(_) => return Err(conflict(types::NOT_FORMULA)),
        _ => return Err(conflict(types::NOT_CLEAR)),
    };
    let bad_bool = || invalid(types::BOOLEAN);
    let bad_date = || invalid(types::DATE);
    let result = match (kind, value) {
        (CellType::String | CellType::RichText, v) => {
            let text = match v {
                V::Text(s) => s,
                V::Number(n) => n.to_string(),
                V::Boolean(b) => if b { "TRUE" } else { "FALSE" }.into(),
                _ => return Err(invalid(types::ERROR_TEXT)),
            };
            if kind == CellType::RichText {
                payload.assignment = CellAssignment::Runs(Runs {
                    key: key.to_owned(),
                    format: None,
                    spans: vec![(text, Default::default())],
                });
                return Ok(());
            }
            V::Text(text)
        },
        (CellType::Number, v @ V::Number(_)) | (CellType::Boolean, v @ V::Boolean(_)) => v,
        (CellType::Number, V::Text(text)) => {
            let n = text
                .trim()
                .parse::<f64>()
                .ok()
                .filter(|v| v.is_normal() || v.to_bits() == 0)
                .ok_or_else(|| invalid(types::NUMBER))?;
            V::Number(n)
        },
        (CellType::Boolean, V::Text(text)) => {
            V::Boolean(types::boolean(&text).ok_or_else(bad_bool)?)
        },
        (CellType::Boolean, V::Number(v)) if v == 1.0 || v == 0.0 => V::Boolean(v == 1.0),
        (CellType::Boolean, _) => return Err(bad_bool()),
        (CellType::Error, V::Text(s)) => {
            let err = litchi_sheet::formula::ErrorValue::from_text(s.trim())
                .and_then(|v| CellError::new(v.code()).ok())
                .ok_or_else(|| invalid(types::ERROR_NAME))?;
            V::Error(err)
        },
        (CellType::Date, v) => {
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
        (CellType::Number, _) => return Err(invalid(types::NUMBER)),
        (CellType::Error, _) => return Err(invalid(types::ERROR)),
    };
    payload.staged_bytes = payload
        .staged_bytes
        .saturating_add(super::native_value_bytes(&result));
    payload.assignment = CellAssignment::Value(result);
    Ok(())
}
