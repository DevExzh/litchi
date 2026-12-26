//! Colour, font and scheme properties on the workbook's single DrawingML theme.

use super::{guard, unsupported};
use crate::part_edit::Staged;
use crate::workbook::SourceBackedWorkbook;
use crate::{EditOptions, Package, Result};
use litchi_drawingml::theme::direct::{self, LIMIT};
use litchi_opc::constants::{content_type as ct, relationship_type as rt};
use litchi_opc::{PackURI, Relationships};

crate::part_edit::family!("workbook theme");

pub use litchi_drawingml::theme::direct::{Fields, SLOTS};

/// Opaque sRGB triples, indexed by [SLOTS]. Unassigned slots are preserved.
pub type Colors = [Option<[u8; 3]>; SLOTS.len()];

/// Validate one proposed typeface in [Fields::fonts] order before editing a workbook.
///
/// # Errors
/// Rejects an unknown slot, an empty Latin face, control characters or more
/// than 256 characters.
pub fn validate_typeface(index: usize, value: &str) -> Result<()> {
    direct::validate_typeface(index, value)
        .map_err(|reason| Error::refused(litchi_core::edit::RefusalKind::InvalidValue, OP, reason))
}

const STRICT_THEME: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships/theme";
const OP: &str = "set_theme_colors";

fn ambiguous() -> Error {
    unsupported(direct::AMBIGUOUS)
}

fn target(links: &Relationships) -> Result<Option<PackURI>> {
    let mut selected = None;
    for link in links
        .iter()
        .filter(|link| matches!(link.reltype(), rt::THEME | STRICT_THEME))
    {
        if selected.is_some()
            || link.is_external()
            || link.target_query().is_some()
            || link.target_fragment().is_some()
            || link.target_path().split('/').any(|p| p == ".")
        {
            return Err(ambiguous());
        }
        selected = Some(link.target_partname().map_err(|_| ambiguous())?);
    }
    Ok(selected)
}

fn refused(error: direct::Error) -> Error {
    match error {
        direct::Error::Refused(reason) => unsupported(reason),
        direct::Error::Theme(error) => error.into(),
        _ => ambiguous(),
    }
}

impl SourceBackedWorkbook {
    /// Whether a workbook relationship identifies a theme part. Checks
    /// the package directory without opening or validating the theme XML.
    pub fn has_theme(&self) -> Result<bool> {
        let package = self.source_backed_package()?;
        let Some(name) = target(package.main_document_part()?.rels())? else {
            return Ok(false);
        };
        Ok(package
            .part(&name)
            .is_ok_and(|part| part.content_type() == ct::OFC_THEME))
    }

    /// Read the directly represented RGB slots of the workbook theme.
    /// Missing or non-scalar palettes have no such projection.
    pub fn theme_colors(&self) -> Result<Colors> {
        let fields = self.theme_fields()?;
        Ok(std::array::from_fn(|i| fields.colors[i]))
    }

    /// Read the workbook theme's directly represented colours, faces and names.
    ///
    /// # Errors
    /// Returns package errors when the related part cannot be loaded.
    pub fn theme_fields(&self) -> Result<Fields> {
        let package = self.source_backed_package()?;
        let Ok(Some(name)) = target(package.main_document_part()?.rels()) else {
            return Ok(Default::default());
        };
        let Ok(part) = package.part(&name) else {
            return Ok(Default::default());
        };
        if part.content_type() != ct::OFC_THEME || part.declared_uncompressed_size()? > LIMIT as u64
        {
            return Ok(Default::default());
        }
        Ok(direct::read(part.data()?.as_bytes()))
    }
}

impl Package {
    /// Whether a workbook relationship identifies a theme part. Checks
    /// the package directory without opening or validating the theme XML.
    pub fn has_theme(&self) -> Result<bool> {
        let opc = self.opc();
        let Some(name) = target(opc.main_document_part()?.rels())? else {
            return Ok(false);
        };
        Ok(opc
            .part_metadata(&name)
            .is_some_and(|part| part.content_type() == ct::OFC_THEME))
    }

    /// Read the directly represented RGB slots of the workbook theme.
    /// Missing or non-scalar palettes have no such projection.
    pub fn theme_colors(&self) -> Result<Colors> {
        let fields = self.theme_fields()?;
        Ok(std::array::from_fn(|i| fields.colors[i]))
    }

    /// Read the workbook theme's directly represented colours, faces and names.
    ///
    /// # Errors
    /// Returns package errors when the related part cannot be loaded.
    pub fn theme_fields(&self) -> Result<Fields> {
        let opc = self.opc();
        let Ok(Some(name)) = target(opc.main_document_part()?.rels()) else {
            return Ok(Default::default());
        };
        let Some(part) = opc.part_metadata(&name) else {
            return Ok(Default::default());
        };
        if part.content_type() != ct::OFC_THEME || part.payload_len()? > LIMIT {
            return Ok(Default::default());
        }
        Ok(direct::read(opc.get_part(&name)?.blob()))
    }

    fn theme_owner(&self) -> Result<PackURI> {
        let opc = self.opc();
        let main = guard::owner(opc)?;
        let name = target(main.rels())?.ok_or_else(|| {
            unsupported("editing theme properties requires an existing workbook theme")
        })?;
        guard::exclusive(opc, &name, true)?;
        let part = opc.part_metadata(&name).ok_or_else(ambiguous)?;
        if part.partname() != &name
            || part.content_type() != ct::OFC_THEME
            || part.payload_len()? > LIMIT
        {
            return Err(ambiguous());
        }
        Ok(name)
    }

    /// Set direct sRGB slots in an existing workbook theme. The new colours
    /// apply to every reference to these slots, including styles, charts,
    /// drawings and header or footer colour codes. References stay unchanged.
    ///
    /// # Errors
    /// Refuses signed changes and ambiguous, shared or transformed colours.
    pub fn set_theme_colors(&self, update: Colors, options: EditOptions) -> Result<Commit> {
        let mut colors = [None; 12];
        colors[..SLOTS.len()].copy_from_slice(&update);
        self.set_theme_fields(colors, Default::default(), options)
    }

    /// Change the specified [Fields] slots. Replacing a system colour with
    /// a different RGB fixes the slot to that colour on every platform.
    /// A change also removes the version of the default theme, because Excel
    /// shows its built-in theme of that version instead of the theme part.
    ///
    /// # Errors
    /// Refuses missing or ambiguous slots, invalid typefaces and signed changes.
    pub fn set_theme_fields(
        &self,
        colors: [Option<[u8; 3]>; 12],
        fonts: [Option<String>; 4],
        options: EditOptions,
    ) -> Result<Commit> {
        let mut staged = Staged::new_with_options(self, OP, options)?;
        if colors.iter().all(Option::is_none) && fonts.iter().all(Option::is_none) {
            return Ok(Commit::new(staged.commit()?));
        }
        for (i, value) in fonts.iter().enumerate() {
            if let Some(value) = value {
                validate_typeface(i, value)?;
            }
        }
        let name = self.theme_owner()?;
        let xml = self.opc().get_part(&name)?.blob();
        let (expected, updated) = direct::rewrite(xml, &colors, &fonts).map_err(refused)?;
        if let Some(output) = updated {
            staged.replace_blob(&name, output)?;
            let main = guard::owner(self.opc())?;
            if let Some(output) = guard::own_theme(main.blob())? {
                staged.replace_blob(main.partname(), output)?;
            }
        }
        let commit = Commit::new(staged.commit()?);
        if commit.package().theme_owner()? != name || commit.package().theme_fields()? != expected {
            return Err(ambiguous());
        }
        Ok(commit)
    }

    /// Apply a theme patch or its inverse to the original owner.
    ///
    /// # Errors
    /// Refuses stale patches, shared targets and signed changes.
    pub fn apply_theme_colors(&self, patch: &Patch) -> Result<Self> {
        if patch.is_noop() {
            return Ok(self.clone());
        }
        let name = self.theme_owner()?;
        let main = self.opc().main_document_part()?.partname();
        if !patch.0.only_changes(&[&name, main]) {
            return Err(ambiguous());
        }
        let output = patch.0.apply(self, OP)?;
        if output.theme_owner()? != name {
            return Err(ambiguous());
        }
        Ok(output)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn edit_reopen_and_reverse_existing_theme() {
        let bytes = include_bytes!("../../../../../test-data/ooxml/xlsx/SimpleNormal.xlsx");
        let source = Package::from_bytes(bytes).unwrap();
        let mut update = Colors::default();
        update[0] = Some([1, 34, 255]);
        let commit = source.set_theme_colors(update, Default::default()).unwrap();
        let after = source.apply_theme_colors(commit.patch()).unwrap();
        assert!(after.same_content(commit.package()).unwrap());
        let saved = Package::from_bytes(&after.to_bytes().unwrap()).unwrap();
        assert_eq!(saved.theme_colors().unwrap()[0], update[0]);
        assert!(
            saved
                .set_theme_colors(update, Default::default())
                .unwrap()
                .patch()
                .is_noop()
        );
        let restored = after.apply_theme_colors(&commit.patch().inverse()).unwrap();
        assert!(source.same_content(&restored).unwrap());
    }
}
