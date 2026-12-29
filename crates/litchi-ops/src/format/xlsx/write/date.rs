//! Preserve the ISO value that get exposes. A standalone clock has no
//! SpreadsheetML date, so write its fraction of a day.
use super::{CellTarget, Result, SheetHandle, Xlsx, invalid_property, native_error, xlsx};
use crate::format::workbook::{cell_type, date::DateFormat};
use xlsx::cell::Value;

pub(super) fn value(text: &str) -> Result<Value> {
    if let Some(seconds) = crate::format::workbook::date::clock(text) {
        return xlsx::cell::Number::try_from(seconds / 86_400.0)
            .map(Value::Number)
            .map_err(native_error);
    }
    if text.as_bytes().get(10) == Some(&b' ') && crate::import::date(text).is_some() {
        return Value::date(text.replace(' ', "T")).map_err(native_error);
    }
    Value::date(text).map_err(|_| invalid_property("type", cell_type::DATE))
}

pub(super) fn kind(value: &Value) -> Option<DateFormat> {
    match value {
        Value::Text(s) => {
            let text = s.as_str().trim();
            if text.as_bytes().get(2) == Some(&b':') {
                Some(DateFormat::Time)
            } else {
                Some(DateFormat::calendar(text.contains(['T', 't', ' '])))
            }
        },
        Value::Date(d) => Some(DateFormat::calendar(d.contains(['T', 't']))),
        Value::Number(n) => n.as_f64().map(DateFormat::number),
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
