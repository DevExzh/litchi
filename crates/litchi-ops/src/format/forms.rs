//! The `forms` view of Word documents: one entry per form field.

use std::fmt;

use serde::Serialize;

/// One form field, addressed by the path that `get` and `set` accept.
#[derive(Clone, Debug, Serialize)]
pub(crate) struct Form {
    pub(super) path: String,
    #[serde(rename = "type")]
    pub(super) kind: std::borrow::Cow<'static, str>,
    pub(super) name: Option<String>,
    pub(super) value: Option<String>,
    pub(super) checked: Option<bool>,
}

/// Write one line per field: path, type, name, then its state or value.
pub(super) fn write(forms: Vec<Form>, out: &mut impl fmt::Write) -> fmt::Result {
    for field in forms {
        // A value may hold line breaks; each field stays on one line.
        let value = field.value.map(|value| value.replace(['\r', '\n'], " "));
        writeln!(
            out,
            "[{}] {} {} {}",
            field.path,
            field.kind,
            field.name.as_deref().unwrap_or(""),
            field
                .checked
                .map(|v| v.to_string())
                .or(value)
                .unwrap_or_default()
        )?;
    }
    Ok(())
}
