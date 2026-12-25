//! Direct colours, typefaces and names of the workbook theme.

use super::{CONTENT_TYPE, find_theme_relationship};
use crate::package::error::Result;
use crate::part_edit::{LinkPolicy, exclusively_owned};
use litchi_drawingml::theme::direct::{self, Fields, LIMIT};
use litchi_opc::{OpcPackage, PackURI, Relationships, SourceBackedPackage};

fn target(relationships: &Relationships) -> Result<Option<PackURI>> {
    Ok(match find_theme_relationship(relationships)? {
        Some(theme) if !theme.is_external() => Some(theme.target_partname()?),
        _ => None,
    })
}

/// The theme part that an edit may change: linked once, of the theme
/// content type and within the size limit.
pub(crate) fn editable(package: &OpcPackage) -> Result<Option<PackURI>> {
    let Some(name) = target(package.main_document_part()?.rels())? else {
        return Ok(None);
    };
    Ok(package
        .get_part(&name)
        .is_ok_and(|part| {
            part.partname() == &name
                && part.content_type() == CONTENT_TYPE
                && part.blob().len() <= LIMIT
        })
        .then_some(name)
        .filter(|name| {
            matches!(
                exclusively_owned(package, [name], LinkPolicy::Exclusive),
                Ok(true)
            )
        }))
}

/// The values the theme of a new workbook states.
pub(crate) fn default_fields() -> Fields {
    direct::read(crate::package::template::theme().as_bytes())
}

/// The values the theme states directly; empty without a readable theme.
pub(crate) fn fields(package: &OpcPackage) -> Result<Fields> {
    let Ok(Some(name)) = target(package.main_document_part()?.rels()) else {
        return Ok(Fields::default());
    };
    Ok(match package.get_part(&name) {
        Ok(part) if part.content_type() == CONTENT_TYPE && part.blob().len() <= LIMIT => {
            direct::read(part.blob())
        },
        _ => Fields::default(),
    })
}

/// [`fields`] of a package that is not in memory; only the theme is loaded.
pub(crate) fn source_fields(package: &SourceBackedPackage) -> Result<Fields> {
    let Ok(Some(name)) = target(package.main_document_part()?.rels()) else {
        return Ok(Fields::default());
    };
    let Ok(part) = package.part(&name) else {
        return Ok(Fields::default());
    };
    if part.content_type() != CONTENT_TYPE || part.declared_uncompressed_size()? > LIMIT as u64 {
        return Ok(Fields::default());
    }
    Ok(direct::read(part.data()?.as_bytes()))
}
