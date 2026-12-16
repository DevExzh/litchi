//! Direct sRGB theme colours on the workbook's single DrawingML theme.

use super::{guard, splice, unsupported};
use crate::part_edit::Staged;
use crate::workbook::SourceBackedWorkbook;
use crate::{EditOptions, Package, Result};
use litchi_core::xml::ReaderOrigin;
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use litchi_opc::constants::{content_type as ct, relationship_type as rt};
use litchi_opc::{BlobPart, OpcPackage, PackURI, Relationships, TargetMode};
use quick_xml::events::Event;
use quick_xml::name::{Namespace, ResolveResult};
use quick_xml::reader::NsReader;
use std::ops::Range;

crate::part_edit::family!("workbook theme");

/// DrawingML slot names in the order used by [Colors].
pub const SLOTS: [&str; 8] = [
    "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink",
];

/// Opaque sRGB triples, indexed by [SLOTS]. Unassigned slots are preserved.
pub type Colors = [Option<[u8; 3]>; SLOTS.len()];

const STRICT_THEME: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships/theme";
const DRAWING: &[u8] = b"http://schemas.openxmlformats.org/drawingml/2006/main";
const STRICT_DRAWING: &[u8] = b"http://purl.oclc.org/ooxml/drawingml/main";
const OP: &str = "set_theme_colors";
const LIMIT: usize = 4 * 1024 * 1024;

fn ambiguous() -> Error {
    unsupported("the workbook needs one unambiguous theme with direct sRGB colours")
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

#[derive(Default)]
struct Palette {
    colors: Colors,
    spans: [Range<usize>; SLOTS.len()],
}

fn rgb(xml: &[u8]) -> Result<[u8; 3]> {
    let raw = std::str::from_utf8(xml).map_err(|_| ambiguous())?;
    let decoded = quick_xml::escape::unescape(raw).map_err(|_| ambiguous())?;
    let text = decoded.trim_matches([' ', '\t', '\n', '\r']);
    if text.len() != 6 || !text.bytes().all(|b| b.is_ascii_hexdigit()) {
        return Err(ambiguous());
    }
    let [_, r, g, b] = u32::from_str_radix(text, 16)
        .map_err(|_| ambiguous())?
        .to_be_bytes();
    Ok([r, g, b])
}

// Inspect the physical tree, including extension content. A slot must
// occur exactly once on the theme/themeElements/clrScheme path and own
// exactly one colour. Transforms would change the requested RGB.
fn palette(xml: &[u8]) -> Result<Palette> {
    if xml.len() > LIMIT || std::str::from_utf8(xml).is_err() {
        return Err(ambiguous());
    }
    let mut reader = NsReader::from_reader(xml);
    let origin = ReaderOrigin::of(xml);
    let mut result = Palette::default();
    let mut depth = 0usize;
    let mut namespace = None;
    let mut elements = false;
    let mut scheme = false;
    let mut in_elements = false;
    let mut in_scheme = false;
    let mut slot: Option<usize> = None;
    let mut extension = None;
    loop {
        let at = origin
            .offset(reader.buffer_position())
            .ok_or_else(ambiguous)?;
        let (binding, event) = reader.read_resolved_event().map_err(|_| ambiguous())?;
        let start = matches!(event, Event::Start(_));
        match event {
            Event::Start(tag) | Event::Empty(tag) => {
                guard::direct(&tag)?;
                let local = tag.local_name();
                let name = local.as_ref();
                let uri = match binding {
                    ResolveResult::Bound(Namespace(DRAWING)) => Some(DRAWING),
                    ResolveResult::Bound(Namespace(STRICT_DRAWING)) => Some(STRICT_DRAWING),
                    _ => None,
                };
                if depth >= 128 || name == b"AlternateContent" {
                    return Err(ambiguous());
                }
                if depth == 0 {
                    if !start || name != b"theme" || namespace.is_some() || uri.is_none() {
                        return Err(ambiguous());
                    }
                    namespace = uri;
                } else if let Some(i) = slot {
                    if depth != 4
                        || name != b"srgbClr"
                        || uri != namespace
                        || result.colors[i].is_some()
                    {
                        return Err(ambiguous());
                    }
                    let range = guard::attribute(xml, at, &tag, b"val")?;
                    result.colors[i] = Some(rgb(&xml[range.clone()])?);
                    result.spans[i] = range;
                } else if name == b"themeElements" {
                    if depth != 1 || !start || uri != namespace || elements {
                        return Err(ambiguous());
                    }
                    elements = true;
                    in_elements = true;
                } else if name == b"clrScheme" {
                    if depth != 2 || !start || !in_elements || uri != namespace || scheme {
                        return Err(ambiguous());
                    }
                    scheme = true;
                    in_scheme = true;
                } else if let Some(i) = SLOTS.iter().position(|key| key.as_bytes() == name) {
                    if depth != 3
                        || !start
                        || !in_scheme
                        || uri != namespace
                        || result.colors[i].is_some()
                    {
                        return Err(ambiguous());
                    }
                    slot = Some(i);
                } else if name == b"extLst" && start {
                    extension.get_or_insert(depth);
                } else if extension.is_some() && name == b"srgbClr" {
                    return Err(ambiguous());
                }
                depth += usize::from(start);
            },
            Event::End(_) => {
                depth = depth.checked_sub(1).ok_or_else(ambiguous)?;
                if extension == Some(depth) {
                    extension = None;
                }
                match depth {
                    3 if slot.take().is_some_and(|i| result.colors[i].is_none()) => {
                        return Err(ambiguous());
                    },
                    2 => in_scheme = false,
                    1 => in_elements = false,
                    _ => {},
                }
            },
            Event::Text(t) if slot.is_some() && !t.iter().all(u8::is_ascii_whitespace) => {
                return Err(ambiguous());
            },
            Event::GeneralRef(_) | Event::CData(_) if slot.is_some() => return Err(ambiguous()),
            Event::DocType(_) => return Err(ambiguous()),
            Event::Eof if depth == 0 && result.colors.iter().all(Option::is_some) => {
                return Ok(result);
            },
            Event::Eof => return Err(ambiguous()),
            _ => {},
        }
    }
}

// Installing a template must not change the meaning of existing theme
// references. Restrict first-theme authoring to plain Transitional books.
fn allow_creation(opc: &OpcPackage) -> Result<PackURI> {
    use crate::raw::namespace::SPREADSHEETML_NAMESPACE;
    let name = PackURI::new("/xl/theme/theme1.xml").map_err(Error::Uri)?;
    guard::exclusive(opc, &name, false)?;
    if opc.part_metadata(&name).is_some()
        || opc
            .source_content_types(opc.read_limits())?
            .has_part_override(&name)
        || opc
            .rels()
            .iter()
            .any(|r| r.reltype() == rt::STRICT_OFFICE_DOCUMENT)
    {
        return Err(ambiguous());
    }
    let mut remaining = LIMIT;
    for part in opc.iter_parts() {
        match part.content_type() {
            ct::OPC_CORE_PROPERTIES | ct::OFC_EXTENDED_PROPERTIES | ct::OFC_CUSTOM_PROPERTIES => {
                continue;
            },
            ct::SML_SHEET_MAIN | ct::SML_WORKSHEET | ct::SML_STYLES | ct::SML_SHARED_STRINGS => {},
            _ => return Err(ambiguous()),
        }
        remaining = remaining
            .checked_sub(part.payload_len()?)
            .ok_or_else(ambiguous)?;
        let mut reader = NsReader::from_reader(opc.get_part(part.partname())?.blob());
        loop {
            match reader.read_resolved_event().map_err(|_| ambiguous())? {
                (
                    ResolveResult::Bound(Namespace(SPREADSHEETML_NAMESPACE)),
                    Event::Start(tag) | Event::Empty(tag),
                ) => {
                    guard::direct(&tag)?;
                    if matches!(
                        tag.local_name().as_ref(),
                        b"scheme"
                            | b"extLst"
                            | b"tablePart"
                            | b"pivotTablePart"
                            | b"AlternateContent"
                    ) {
                        return Err(ambiguous());
                    }
                    for a in tag.checked_attributes() {
                        if a.map_err(|_| ambiguous())?.key.local_name().as_ref() == b"theme" {
                            return Err(ambiguous());
                        }
                    }
                },
                (_, Event::Start(_) | Event::Empty(_) | Event::DocType(_)) => {
                    return Err(ambiguous());
                },
                (_, Event::Eof) => break,
                _ => {},
            }
        }
    }
    Ok(name)
}

fn create(opc: &mut OpcPackage, owner: &PackURI, name: &PackURI, xml: Vec<u8>) -> Result<()> {
    let limits = opc.read_limits();
    let links = opc.get_part(owner)?.rels();
    let id = (1..=links.len() + 1)
        .map(|i| format!("rId{i}"))
        .find(|id| links.get(id).is_none())
        .ok_or_else(ambiguous)?;
    let path = name.relative_ref(owner.base_uri());
    let types = if opc.retained_content_types_xml()?.is_some() {
        Some(
            opc.source_content_types(limits)?
                .with_part_overrides(&[(name, ct::OFC_THEME)], limits.max_content_types_bytes())?,
        )
    } else {
        None
    };
    opc.try_add_part(Box::new(BlobPart::new(
        name.clone(),
        ct::OFC_THEME.into(),
        xml,
    )))?;
    if opc.retained_relationships_xml(owner)?.is_some() {
        let before = opc.source_relationships(owner, limits)?;
        let after = before.with_relationship(
            rt::THEME,
            &path,
            &id,
            TargetMode::Internal,
            limits.max_relationship_xml_bytes(),
        )?;
        opc.try_replace_relationships(&before, &after, limits)?;
    } else {
        opc.get_part_mut(owner)?.rels_mut().try_add_relationship(
            rt::THEME.into(),
            path,
            id,
            TargetMode::Internal,
        )?;
    }
    if let Some(after) = types {
        let before = opc.source_content_types(limits)?;
        opc.try_replace_content_types(before.bytes(), &after, limits)?;
    }
    Ok(())
}

impl SourceBackedWorkbook {
    /// Read the directly represented RGB slots of the workbook theme.
    /// Missing or non-scalar palettes have no such projection.
    pub fn theme_colors(&self) -> Result<Colors> {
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
        Ok(palette(part.data()?.as_bytes()).unwrap_or_default().colors)
    }
}

impl Package {
    /// Read the directly represented RGB slots of the workbook theme.
    /// Missing or non-scalar palettes have no such projection.
    pub fn theme_colors(&self) -> Result<Colors> {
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
        Ok(palette(opc.get_part(&name)?.blob())
            .unwrap_or_default()
            .colors)
    }

    fn theme_owner(&self) -> Result<(PackURI, Option<PackURI>)> {
        let opc = self.opc();
        let main = guard::owner(opc)?;
        let selected = target(main.rels())?;
        if let Some(name) = &selected {
            guard::exclusive(opc, name, true)?;
            let part = opc.part_metadata(name).ok_or_else(ambiguous)?;
            if part.partname() != name
                || part.content_type() != ct::OFC_THEME
                || part.payload_len()? > LIMIT
            {
                return Err(ambiguous());
            }
        }
        Ok((main.partname().clone(), selected))
    }

    /// Set direct sRGB theme slots. Plain Transitional books without
    /// theme dependencies may acquire their first theme.
    ///
    /// # Errors
    /// Refuses signed changes and ambiguous, shared or transformed colours.
    pub fn set_theme_colors(&self, update: Colors, options: EditOptions) -> Result<Commit> {
        let mut staged = Staged::new_with_options(self, OP, options)?;
        if update.iter().all(Option::is_none) {
            return Ok(Commit::new(staged.commit()?));
        }
        let (owner, selected) = self.theme_owner()?;
        let opc = self.opc();
        let (name, xml) = match &selected {
            Some(name) => (name.clone(), opc.get_part(name)?.blob()),
            None => (
                allow_creation(opc)?,
                crate::package::template::default_theme_xml().as_bytes(),
            ),
        };
        let before = palette(xml)?;
        let mut expected = before.colors;
        let mut edits = Vec::new();
        for (i, color) in update.into_iter().enumerate() {
            if let Some([r, g, b]) = color
                && color != before.colors[i]
            {
                expected[i] = color;
                edits.push((before.spans[i].clone(), format!("{r:02X}{g:02X}{b:02X}")));
            }
        }
        if selected.is_none() {
            let output = splice(xml, edits)?;
            staged.update(|opc| create(opc, &owner, &name, output))?;
        } else if !edits.is_empty() {
            staged.replace_blob(&name, splice(xml, edits)?)?;
        }
        let commit = Commit::new(staged.commit()?);
        if commit.package().theme_owner()?.1.as_ref() != Some(&name)
            || commit.package().theme_colors()? != expected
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
        let (owner, name) = self.theme_owner()?;
        let before = match name {
            Some(n) => n,
            None => allow_creation(self.opc())?,
        };
        let output = patch.0.apply(self, OP)?;
        let (other, name) = output.theme_owner()?;
        let after = match name {
            Some(n) => n,
            None => allow_creation(output.opc())?,
        };
        if owner != other
            || before != after
            || patch.0.single_part_name().is_some_and(|n| *n != before)
        {
            return Err(ambiguous());
        }
        Ok(output)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn add_reopen_and_reverse_first_theme() {
        let fresh = Package::new().unwrap();
        let reopened = Package::from_bytes(&fresh.to_bytes().unwrap()).unwrap();
        for source in [fresh, reopened] {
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
}
