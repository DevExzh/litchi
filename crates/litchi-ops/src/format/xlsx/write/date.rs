//! Preserve the ISO value that get exposes. A standalone clock has no
//! SpreadsheetML date, so write its fraction of a day.
use super::{CellTarget, Result, SheetHandle, Xlsx, invalid_property, native_error, xlsx};
use crate::format::workbook::{cell_type, date::DateFormat};
use xlsx::cell::Value;

pub(super) fn value(text: &str) -> Result<Value> {
    let text = crate::format::workbook::date::input(text, "type")?;
    if let Some(seconds) = crate::format::workbook::date::clock(&text) {
        return xlsx::cell::Number::try_from(seconds / 86_400.0)
            .map(Value::Number)
            .map_err(native_error);
    }
    Value::date(text.as_ref()).map_err(|_| invalid_property("type", cell_type::DATE))
}

pub(super) fn kind(value: &Value) -> Option<DateFormat> {
    match value {
        Value::Text(s) => {
            let text = s.as_str().trim();
            if matches!(text.as_bytes().get(1..3), Some([b':', _] | [_, b':'])) {
                Some(DateFormat::Time)
            } else {
                Some(DateFormat::excel_calendar(
                    text,
                    text.contains(['T', 't', ' ']),
                ))
            }
        },
        Value::Date(d) => Some(DateFormat::excel_calendar(d, d.contains(['T', 't']))),
        Value::Number(n) => n.as_f64().filter(|v| *v >= 0.0).map(DateFormat::number),
        _ => None,
    }
}

/// Excel reads a pre-epoch ISO cell as #VALUE!. Keep its spelling as
/// text, just as when importing the same value from a delimited file.
pub(super) fn before_epoch(file: &Xlsx, value: &mut Value, kind: &mut Option<DateFormat>) {
    use litchi_core::sheet::WorkbookTrait as _;
    if let Value::Date(date) = value {
        let epoch = if file.is_1904_date_system() {
            "1904-"
        } else {
            "1900-"
        };
        if date.as_str() < epoch {
            *value = Value::text(date.as_str());
            *kind = None;
        }
    }
}

pub(super) fn format_for(
    file: &Xlsx,
    target: CellTarget,
    kind: DateFormat,
    explicit: bool,
) -> Result<Option<&'static str>> {
    let format = match SheetHandle::at(file, target.sheet)? {
        Some(sheet) => sheet.effective_format(target.address)?,
        None => None,
    };
    let code = format
        .as_ref()
        .map_or("General", |f| f.number_format().code().unwrap_or(""));
    Ok(if explicit {
        (code != kind.code()).then_some(kind.code())
    } else {
        kind.default_for(code)
    })
}

/// Reading old ISO cells is lossless. Repeating an exact stored spelling
/// must not turn an unchanged producer cell into a newly authored value.
pub(super) fn repeats(
    file: &Xlsx,
    target: &super::TargetArg<'_>,
    props: &super::Props<'_>,
) -> Result<bool> {
    use super::super::node::CellState;
    use crate::Key;
    if props.len() != 2
        || !props
            .get(Key::wire("type"))
            .and_then(|v| v.as_text())
            .is_some_and(|s| s.eq_ignore_ascii_case("date"))
    {
        return Ok(false);
    }
    let Some(text) = props
        .get(Key::wire("value"))
        .or_else(|| props.get(Key::wire("text")))
        .and_then(|v| v.as_text())
    else {
        return Ok(false);
    };
    if text.as_bytes().get(4) != Some(&b'-')
        || matches!(Value::date(text),Ok(Value::Date(d)) if d.as_str()==text)
    {
        return Ok(false);
    }
    let Some(path) = target.path() else {
        return Ok(false);
    };
    let node = crate::path::resolve::get(&super::Nav::new(file), path)?;
    Ok(
        matches!(node.cell_state()?,Some(CellState::Stored(xlsx::Cell::Value(Value::Date(d)))) if d.as_str()==text),
    )
}
