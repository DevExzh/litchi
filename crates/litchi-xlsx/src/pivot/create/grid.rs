//! Map the saved report cells to worksheet edits.
use crate::cell::{Content, ErrorValue, Number, Value};
use crate::raw::worksheet::edit::Action;
use crate::{Address, Result};
pub(in crate::pivot) use litchi_sheet::pivot::Grid;
use litchi_sheet::pivot::{OutputCell, Value as ResultValue};
use std::collections::BTreeMap;
fn action((at, value, style): OutputCell) -> Result<(Address, Action)> {
    let value = match value {
        ResultValue::Text(s) => Value::text(s),
        ResultValue::Number(n) => Value::Number(Number::new(n.to_string())?),
        ResultValue::Date(d) => Value::date(d)?,
        ResultValue::Error(e) => Value::Error(ErrorValue::parse(&e)),
    };
    let mut action = Action::set(Content::Value(value));
    if let Some(style) = style {
        action.merge(Action::style(style));
    }
    Ok((at, action))
}

/// The worksheet edits of a report. The last result for a cell counts.
#[inline(never)]
pub(in crate::pivot) fn actions(output: Vec<OutputCell>) -> Result<BTreeMap<Address, Action>> {
    output.into_iter().map(action).collect()
}
