//! Colour, font and scheme properties on the workbook's single DrawingML theme.

use super::{guard, splice, unsupported};
use crate::part_edit::Staged;
use crate::workbook::SourceBackedWorkbook;
use crate::{EditOptions, Package, Result};
use litchi_core::xml::ReaderOrigin;
use litchi_drawingml::theme::{FontSet, codec};
use litchi_ooxml_common::xml::unqualified_attribute_value;
use litchi_opc::constants::{content_type as ct, relationship_type as rt};
use litchi_opc::{PackURI, Relationships};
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

/// Scalars from the workbook theme. Empty names and typefaces are omitted on read.
#[derive(Debug, Default, PartialEq, Eq)]
pub struct Fields {
    /// The slots in [SLOTS], followed by dk1, dk2, lt1 and lt2.
    pub colors: [Option<[u8; 3]>; 12],
    /// Major Latin, major East Asian, minor Latin and minor East Asian faces.
    pub fonts: [Option<String>; 4],
    /// Theme, colour scheme, font scheme and format scheme names.
    pub names: [Option<String>; 4],
}

impl Fields {
    // Keep empty attributes distinguishable from absent ones during editing.
    fn reported(mut self) -> Self {
        for text in self.fonts.iter_mut().chain(&mut self.names) {
            if text.as_deref() == Some("") {
                *text = None;
            }
        }
        self
    }
}

/// Validate one proposed typeface in [Fields::fonts] order before editing a workbook.
///
/// # Errors
/// Rejects an unknown slot, an empty Latin face, control characters or more
/// than 256 characters.
pub fn validate_typeface(index: usize, value: &str) -> Result<()> {
    let reason = if index >= 4 {
        "unknown theme typeface slot"
    } else if matches!(index, 0 | 2) && value.is_empty() {
        "a Latin theme typeface cannot be empty"
    } else if value.chars().count() > 256
        || value
            .chars()
            .any(|c| c.is_control() || matches!(c, '\u{fffe}' | '\u{ffff}'))
    {
        "expected a theme typeface of at most 256 printable characters"
    } else {
        return Ok(());
    };
    Err(Error::refused(
        litchi_core::edit::RefusalKind::InvalidValue,
        OP,
        reason,
    ))
}

const STRICT_THEME: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships/theme";
const DRAWING: &[u8] = b"http://schemas.openxmlformats.org/drawingml/2006/main";
const STRICT_DRAWING: &[u8] = b"http://purl.oclc.org/ooxml/drawingml/main";
const OP: &str = "set_theme_colors";
const LIMIT: usize = 4 * 1024 * 1024;

fn ambiguous() -> Error {
    unsupported("the workbook needs one unambiguous theme with direct sRGB accents and hyperlinks")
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
    fields: Fields,
    spans: [Range<usize>; 12],
    systems: [Option<Range<usize>>; 12],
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
    // An unsupported dark/light colour or font must not take away access
    // to the independently editable accents and hyperlinks.
    scan(xml, true).or_else(|_| scan(xml, false))
}

fn scan(xml: &[u8], extended: bool) -> Result<Palette> {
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
    let mut seen_slots = [false; 12];
    let mut extension = None;
    let mut in_fonts = false;
    let mut face = None;
    let mut seen = [false; 4];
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
                    let system = i >= SLOTS.len() && name == b"sysClr";
                    if depth != 4
                        || (!system && name != b"srgbClr")
                        || uri != namespace
                        || !result.spans[i].is_empty()
                    {
                        if i < SLOTS.len() {
                            return Err(ambiguous());
                        }
                        // An unsupported choice or a transform invalidates
                        // just this optional dark/light slot.
                        result.fields.colors[i] = None;
                        slot = None;
                    } else {
                        let key = if system {
                            b"lastClr".as_slice()
                        } else {
                            b"val"
                        };
                        let color = guard::attribute(xml, at, &tag, key)
                            .and_then(|range| Ok((rgb(&xml[range.clone()])?, range)));
                        match color {
                            Ok((value, range)) => {
                                result.fields.colors[i] = Some(value);
                                result.spans[i] = range;
                                if system {
                                    result.systems[i] = Some(
                                        at..origin
                                            .offset(reader.buffer_position())
                                            .ok_or_else(ambiguous)?,
                                    );
                                }
                            },
                            Err(_) if i >= SLOTS.len() => slot = None,
                            Err(err) => return Err(err),
                        }
                    }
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
                } else if let Some(i) = SLOTS
                    .iter()
                    .chain(["dk1", "dk2", "lt1", "lt2"].iter())
                    .take(if extended { 12 } else { SLOTS.len() })
                    .position(|key| key.as_bytes() == name)
                {
                    if depth != 3
                        || !start
                        || !in_scheme
                        || uri != namespace
                        || std::mem::replace(&mut seen_slots[i], true)
                    {
                        return Err(ambiguous());
                    }
                    slot = Some(i);
                } else if name == b"extLst" && start {
                    extension.get_or_insert(depth);
                } else if extension.is_some() && name == b"srgbClr" {
                    return Err(ambiguous());
                }
                if extended && uri == namespace {
                    let scheme = match (depth, name) {
                        (0, b"theme") => Some(0),
                        (2, b"clrScheme") if in_elements => Some(1),
                        (2, b"fontScheme") if in_elements => {
                            in_fonts = start;
                            Some(2)
                        },
                        (2, b"fmtScheme") if in_elements => Some(3),
                        _ => None,
                    };
                    if let Some(i) = scheme {
                        if std::mem::replace(&mut seen[i], true) {
                            return Err(ambiguous());
                        }
                        result.fields.names[i] =
                            unqualified_attribute_value(&tag, b"name", tag.decoder())?;
                    } else if depth == 3 && in_fonts && start {
                        face = match name {
                            b"majorFont" => Some(0),
                            b"minorFont" => Some(2),
                            _ => None,
                        };
                    } else if depth == 4
                        && let Some(base) = face
                        && matches!(name, b"latin" | b"ea")
                    {
                        let i = base + usize::from(name == b"ea");
                        if result.fields.fonts[i].is_some() {
                            return Err(ambiguous());
                        }
                        result.fields.fonts[i] =
                            unqualified_attribute_value(&tag, b"typeface", tag.decoder())?;
                    }
                }
                depth += usize::from(start);
            },
            Event::End(_) => {
                depth = depth.checked_sub(1).ok_or_else(ambiguous)?;
                if extension == Some(depth) {
                    extension = None;
                }
                match depth {
                    3 if slot
                        .take()
                        .is_some_and(|i| i < SLOTS.len() && result.fields.colors[i].is_none()) =>
                    {
                        return Err(ambiguous());
                    },
                    4 => {
                        if let Some(i) = slot
                            && let Some(span) = &mut result.systems[i]
                        {
                            span.end = origin
                                .offset(reader.buffer_position())
                                .ok_or_else(ambiguous)?;
                        }
                    },
                    3 => face = None,
                    2 => {
                        in_scheme = false;
                        in_fonts = false;
                    },
                    1 => in_elements = false,
                    _ => {},
                }
            },
            Event::Text(t) if slot.is_some() && !t.iter().all(u8::is_ascii_whitespace) => {
                return Err(ambiguous());
            },
            Event::GeneralRef(_) | Event::CData(_) if slot.is_some() => return Err(ambiguous()),
            Event::DocType(_) => return Err(ambiguous()),
            Event::Eof
                if depth == 0
                    && result.fields.colors[..SLOTS.len()]
                        .iter()
                        .all(Option::is_some) =>
            {
                return Ok(result);
            },
            Event::Eof => return Err(ambiguous()),
            _ => {},
        }
    }
}

// Preserve the prefix and any local namespace declarations when changing
// the colour choice. Only an untransformed system colour reaches this point.
fn system_rgb(xml: &[u8], rgb: String) -> Result<String> {
    let mut reader = quick_xml::Reader::from_reader(xml);
    let event = reader.read_event().map_err(|_| ambiguous())?;
    let (Event::Empty(tag) | Event::Start(tag)) = event else {
        return Err(ambiguous());
    };
    let end = reader.buffer_position() as usize;
    let name = tag.name().as_ref().len() + 1;
    let opening =
        crate::sheet::settings::attrs(&xml[..end], &[("val", Some(rgb)), ("lastClr", None)])?;
    let mut text = String::from_utf8(opening).map_err(|_| ambiguous())?;
    text.replace_range(name - 6..name, "srgbClr");
    if end < xml.len() {
        let tail = std::str::from_utf8(&xml[end..]).map_err(|_| ambiguous())?;
        let at = tail.rfind("sysClr").ok_or_else(ambiguous)?;
        text.push_str(&tail[..at]);
        text.push_str("srgbClr");
        text.push_str(&tail[at + 6..]);
    }
    Ok(text)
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
        Ok(palette(part.data()?.as_bytes())
            .unwrap_or_default()
            .fields
            .reported())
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
        Ok(palette(opc.get_part(&name)?.blob())
            .unwrap_or_default()
            .fields
            .reported())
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
        let before = palette(xml)?;
        let mut expected = before.fields;
        let mut edits = Vec::new();
        for (i, color) in colors.into_iter().enumerate() {
            if let Some([r, g, b]) = color
                && color != expected.colors[i]
            {
                if expected.colors[i].is_none() {
                    return Err(unsupported(
                        "the selected theme colour needs direct RGB or an untransformed system colour with stored RGB",
                    ));
                }
                expected.colors[i] = color;
                let rgb = format!("{r:02X}{g:02X}{b:02X}");
                if let Some(span) = &before.systems[i] {
                    edits.push((span.clone(), system_rgb(&xml[span.clone()], rgb)?));
                } else {
                    edits.push((before.spans[i].clone(), rgb));
                }
            }
        }
        let mut updated = (!edits.is_empty())
            .then(|| splice(xml, edits))
            .transpose()?;
        if fonts
            .iter()
            .zip(&expected.fonts)
            .any(|(new, old)| new.is_some() && new != old)
        {
            let input = updated.as_deref().unwrap_or(xml);
            let limits = codec::Limits::new(LIMIT);
            let source = codec::read_with_format_scheme(input, limits)?.0.fonts;
            let mut major = source.major().clone();
            let mut minor = source.minor().clone();
            let faces = [
                &mut major.latin,
                &mut major.east_asian,
                &mut minor.latin,
                &mut minor.east_asian,
            ];
            for ((face, requested), expected) in
                faces.into_iter().zip(fonts).zip(&mut expected.fonts)
            {
                if let Some(value) = requested {
                    if expected.is_none() {
                        return Err(unsupported(
                            "the requested theme face has no typeface attribute",
                        ));
                    }
                    *face = value.clone();
                    *expected = Some(value);
                }
            }
            let fonts = FontSet::new(source.name(), major, minor);
            updated = Some(codec::replace_typefaces(input, &fonts, limits)?);
        }
        if let Some(output) = updated {
            staged.replace_blob(&name, output)?;
        }
        let commit = Commit::new(staged.commit()?);
        if commit.package().theme_owner()? != name
            || commit.package().theme_fields()? != expected.reported()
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
        let name = self.theme_owner()?;
        if patch.0.single_part_name() != Some(&name) {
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
