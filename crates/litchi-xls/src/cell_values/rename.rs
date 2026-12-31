//! Durable sheet renames retain the exact spelling of each link qualifier.
use super::{Edit, Error, Result, StructuralChange};
use serde_json::Value;

/// Qualifiers in physical HLink order. A sheet name cannot contain NUL.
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
    let (name, restore) = parse(value)?;
    let invalid = || Error::InvalidData("invalid worksheet rename or hyperlink spelling".into());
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

pub(super) fn parse(value: &Value) -> Result<(&str, Option<&String>)> {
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
    Ok((name, restore))
}

impl Edit {
    pub(super) fn rename_tab(
        &mut self,
        selector: super::Selector<'_>,
        name: &str,
        restore: String,
    ) -> Result<()> {
        use super::{resolve_tab, structural, tabs};
        use litchi_core::edit::RefusalKind;
        let catalog = tabs::catalog(&self.source.inner.workbook_stream)?;
        let position = resolve_tab(&catalog, selector)?;
        if !matches!(catalog[position].kind, 1 | 2) {
            return Err(Error::WorksheetNotFound("chart or macro tab".into()));
        }
        if catalog[position].name == name {
            return Ok(());
        }
        self.require_tab_edit(false)?;
        structural::validate_sheet_name(name)?;
        if catalog
            .iter()
            .enumerate()
            .any(|(i, t)| i != position && crate::sheet_name::equivalent(&t.name, name))
        {
            return Err(Error::refused(
                RefusalKind::InvalidValue,
                "rename sheet",
                "sheet name would be ambiguous",
            ));
        }
        self.stage_tab_change(
            &catalog,
            tabs::TabChangeKind::Rename {
                position,
                name: name.to_owned(),
                links: Box::new(LinkSpellings {
                    restore,
                    ..Default::default()
                }),
            },
            None,
        )
    }
}
