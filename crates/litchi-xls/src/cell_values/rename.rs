//! Durable sheet renames retain the exact spelling of each link qualifier.
use super::{Edit, Error, Result, StructuralChange};
use serde_json::Value;

/// Qualifiers in physical HLink order. A sheet name cannot contain NUL. The
/// sheet texts of pivot sources come first, enclosed in NUL.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub(crate) struct LinkSpellings {
    pub(crate) source: String,
    pub(crate) restore: String,
}

// Keep accepting ordinary name-only patches. Only a rename restoring
// hyperlink text needs the second field.
pub(super) fn value(name: &str, forms: &str) -> Value {
    let name = Value::String(name.to_owned());
    if forms.is_empty() {
        name
    } else {
        Value::Array(vec![name, Value::String(forms.to_owned())])
    }
}

pub(super) fn stage<'a>(edit: &mut Edit, sheet: usize, value: &'a Value) -> Result<&'a str> {
    let invalid = || Error::InvalidData("invalid worksheet rename or hyperlink spelling".into());
    let (name, restore) = match value {
        Value::String(name) => (name, None),
        Value::Array(items) => match items.as_slice() {
            [Value::String(name), Value::String(forms)] if forms.ends_with('\0') => {
                (name, Some(forms))
            },
            _ => return Err(invalid()),
        },
        _ => return Err(invalid()),
    };
    let next = edit.structural_changes.len();
    edit.rename_sheet(sheet.into(), name)?;
    if let Some(forms) = restore {
        let Some(StructuralChange::RenameSheet { links, .. }) =
            edit.structural_changes.get_mut(next)
        else {
            return Err(invalid());
        };
        links.restore.clone_from(forms);
    }
    Ok(name)
}
