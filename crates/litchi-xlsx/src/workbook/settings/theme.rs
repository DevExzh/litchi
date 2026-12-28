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

    fn theme_owner(&self) -> Result<Option<PackURI>> {
        let opc = self.opc();
        let main = guard::owner(opc)?;
        let Some(name) = target(main.rels())? else {
            return Ok(None);
        };
        guard::exclusive(opc, &name, true)?;
        let part = opc.part_metadata(&name).ok_or_else(ambiguous)?;
        if part.partname() != &name
            || part.content_type() != ct::OFC_THEME
            || part.payload_len()? > LIMIT
        {
            return Err(ambiguous());
        }
        Ok(Some(name))
    }

    /// Set direct sRGB slots, creating an Office theme if absent. The new colours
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
        mut colors: [Option<[u8; 3]>; 12],
        mut fonts: [Option<String>; 4],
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
        let owner = self.theme_owner()?;
        let main = self.opc().main_document_part()?;
        let xml = match &owner {
            Some(name) => self.opc().get_part(name)?.blob(),
            None => {
                // Match Excel 2024's implicit workbook theme. The template
                // already supplies the system colours and empty East Asian faces.
                static DEFAULTS: [(usize, [u8; 3]); 10] = [
                    (0, [0x15, 0x60, 0x82]),
                    (1, [0xe9, 0x71, 0x32]),
                    (2, [0x19, 0x6b, 0x24]),
                    (3, [0x0f, 0x9e, 0xd5]),
                    (4, [0xa0, 0x2b, 0x93]),
                    (5, [0x4e, 0xa7, 0x2e]),
                    (6, [0x46, 0x78, 0x86]),
                    (7, [0x96, 0x60, 0x7d]),
                    (9, [0x0e, 0x28, 0x41]),
                    (11, [0xe8, 0xe8, 0xe8]),
                ];
                for &(i, rgb) in &DEFAULTS {
                    colors[i].get_or_insert(rgb);
                }
                fonts[0].get_or_insert_with(|| "Aptos Display".into());
                fonts[2].get_or_insert_with(|| "Aptos Narrow".into());
                crate::package::template::default_theme_xml().as_bytes()
            },
        };
        let (expected, updated) = direct::rewrite(xml, &colors, &fonts).map_err(refused)?;
        let name = if let Some(name) = owner {
            let Some(output) = updated else {
                return Ok(Commit::new(staged.commit()?));
            };
            staged.replace_blob(&name, output)?;
            name
        } else {
            install(&mut staged, main, updated.unwrap_or_else(|| xml.to_vec()))?
        };
        if let Some(output) = guard::own_theme(main.blob())? {
            staged.replace_blob(main.partname(), output)?;
        }
        let commit = Commit::new(staged.commit()?);
        if commit.package().theme_owner()? != Some(name)
            || commit.package().theme_fields()? != expected
        {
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
        let before = self.theme_owner()?;
        let main = self.opc().main_document_part()?.partname();
        let mut output = patch.0.apply(self, OP)?;
        // Rebuilding the workbook part can leave a canonical relationship
        // member unbound. Restore its source binding too, so the reverse
        // patch sees the same member that the forward patch recorded.
        if self.opc().retained_relationships_xml(main)?.is_some()
            && output.opc().retained_relationships_xml(main)?.is_none()
        {
            let mut graph = output.opc().clone();
            let limits = graph.read_limits();
            let updated = graph.source_relationships(main, limits)?;
            *graph.get_part_mut(main)?.rels_mut() = self.opc().get_part(main)?.rels().clone();
            let current = graph.source_relationships(main, limits)?;
            graph.try_replace_relationships(&current, &updated, limits)?;
            output = self.derive(graph)?;
        }
        let after = output.theme_owner()?;
        let name = before.as_ref().or(after.as_ref()).ok_or_else(ambiguous)?;
        if !patch.0.only_changes(&[name, main]) || after.as_ref().is_some_and(|n| n != name) {
            return Err(ambiguous());
        }
        if before.is_none() || after.is_none() {
            let absent = if before.is_none() { self } else { &output };
            guard::exclusive(absent.opc(), name, false)?;
        }
        Ok(output)
    }
}

// A theme is implicit in the workbook. Never reuse an unresolved r:id
// from its XML (including a character reference in the attribute).
fn install(staged: &mut Staged, main: &dyn litchi_opc::Part, xml: Vec<u8>) -> Result<PackURI> {
    use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
    use quick_xml::events::Event;
    let opc = staged.opc_mut()?;
    // Do not regenerate an incompatible producer manifest. An earlier
    // structural edit may already have an authored manifest instead.
    if opc.is_unmodified_owned_source() && opc.retained_content_types_xml()?.is_none() {
        return Err(ambiguous());
    }
    let name = opc.next_partname("/xl/theme/theme%d.xml")?;
    guard::exclusive(opc, &name, false)?;
    let mut reader = quick_xml::Reader::from_reader(main.blob());
    let mut next = 1;
    let mut dangling = false;
    loop {
        match reader.read_event().map_err(|_| ambiguous())? {
            Event::Start(tag) | Event::Empty(tag) => {
                for attr in tag.checked_attributes() {
                    let attr = attr.map_err(|_| ambiguous())?;
                    let value = attr
                        .decoded_and_normalized_value(
                            quick_xml::XmlVersion::Implicit1_0,
                            reader.decoder(),
                        )
                        .map_err(|_| ambiguous())?;
                    if let Some(n) = value
                        .trim()
                        .strip_prefix("rIdTheme")
                        .and_then(|n| n.parse::<u32>().ok())
                    {
                        dangling |= attr.key.local_name().as_ref() == b"id"
                            && main.rels().get(value.trim()).is_none();
                        next = next.max(n.checked_add(1).ok_or_else(ambiguous)?);
                    }
                }
            },
            Event::Eof => break,
            _ => {},
        }
    }
    // A dangling theme ID together with a reserved part name leaves
    // the workbook's intended theme owner ambiguous.
    if dangling
        && opc
            .source_content_types(opc.read_limits())
            .map_or(true, |types| types.has_part_override(&name))
    {
        return Err(ambiguous());
    }
    let id = (next..=u32::MAX)
        .map(|i| format!("rIdTheme{i}"))
        .find(|id| main.rels().get(id).is_none())
        .ok_or_else(ambiguous)?;
    let (kind, xml) = if opc
        .rels()
        .iter()
        .any(|r| r.reltype() == rt::STRICT_OFFICE_DOCUMENT)
    {
        let strict = std::str::from_utf8(&xml)
            .map_err(|_| ambiguous())?
            .replacen(
                "http://schemas.openxmlformats.org/drawingml/2006/main",
                "http://purl.oclc.org/ooxml/drawingml/main",
                1,
            );
        (STRICT_THEME, strict.into_bytes())
    } else {
        (rt::THEME, xml)
    };
    super::install_part(opc, main.partname(), &name, &id, ct::OFC_THEME, kind, xml)?;
    staged.touch(main.partname());
    staged.touch(&name);
    Ok(name)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn apply_and_reverse_theme_creation() {
        let blank = Package::new().unwrap();
        for source in [
            Package::from_bytes(&blank.to_bytes().unwrap()).unwrap(),
            blank,
        ] {
            assert!(!source.has_theme().unwrap());
            let mut colors = Colors::default();
            colors[0] = Some([255, 0, 0]);
            let commit = source.set_theme_colors(colors, Default::default()).unwrap();
            let after = source.apply_theme_colors(commit.patch()).unwrap();
            assert_eq!(after.theme_colors().unwrap()[0], colors[0]);
            let restored = after.apply_theme_colors(&commit.patch().inverse()).unwrap();
            assert!(source.same_content(&restored).unwrap());
        }
    }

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
