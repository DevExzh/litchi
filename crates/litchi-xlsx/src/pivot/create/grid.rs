//! Map the saved report cells to worksheet edits.
use crate::cell::{Content, ErrorValue, Number, Value};
use crate::raw::worksheet::edit::Action;
use crate::{Address, Result};
pub(in crate::pivot) use litchi_sheet::pivot::Grid;
use litchi_sheet::pivot::{OutputCell, Value as ResultValue};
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

/// Insert each result once, retaining any cells vacated by a moved report.
#[inline(never)]
pub(in crate::pivot) fn apply(
    cells: &mut std::collections::BTreeMap<Address, Action>,
    output: Vec<OutputCell>,
) -> Result<()> {
    for cell in output {
        let (at, mut action) = action(cell)?;
        // A cell of the old report must not pass its format on.
        if matches!(cells.get(&at), Some(Action::Remove)) {
            action.merge(Action::reset_style());
        }
        cells.insert(at, action);
    }
    Ok(())
}
