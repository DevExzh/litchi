//! Colour slots, typefaces and scheme names that a theme states directly,
//! and edits that replace exactly those values in the theme's markup.
//!
//! Excel XML and binary workbooks store the same theme part, so both use
//! this reader and writer. Everything but the changed values keeps its bytes.

use super::{FontSet, codec};
use litchi_core::xml::ReaderOrigin;
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use litchi_ooxml_common::xml::unqualified_attribute_value;
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::{Namespace, ResolveResult};
use quick_xml::reader::NsReader;
use std::ops::Range;

/// DrawingML slot names in the order of the first eight entries of [Fields::colors].
pub const SLOTS: [&str; 8] = [
    "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink",
];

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
    /// Leave out empty names and typefaces. An edit keeps them, because an
    /// empty attribute differs from an absent one.
    #[must_use]
    pub fn reported(mut self) -> Self {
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
pub fn validate_typeface(index: usize, value: &str) -> Result<(), &'static str> {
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
    Err(reason)
}

const DRAWING: &[u8] = b"http://schemas.openxmlformats.org/drawingml/2006/main";
const STRICT_DRAWING: &[u8] = b"http://purl.oclc.org/ooxml/drawingml/main";

/// The largest theme part these functions read.
pub const LIMIT: usize = 4 * 1024 * 1024;

/// Why a theme part has no unique place for a direct value.
pub const AMBIGUOUS: &str =
    "the workbook needs one unambiguous theme with direct sRGB accents and hyperlinks";

/// A failed read or edit of direct theme values.
#[derive(Debug, thiserror::Error)]
#[non_exhaustive]
pub enum Error {
    /// The theme cannot hold the requested change.
    #[error("{0}")]
    Refused(&'static str),
    /// The theme markup cannot be read.
    #[error(transparent)]
    Theme(#[from] crate::Error),
}

type Result<T, E = Error> = std::result::Result<T, E>;

fn ambiguous() -> Error {
    Error::Refused(AMBIGUOUS)
}

fn disputed() -> Error {
    Error::Refused("the property has competing or non-navigable XML owners")
}

/// A namespace name with character references can mean something else to
/// another reader, and `ProcessContent` can select other markup.
fn direct(tag: &BytesStart<'_>) -> Result<()> {
    for attribute in tag.checked_attributes() {
        let attribute = attribute.map_err(|_| disputed())?;
        let name = attribute.key.as_ref();
        if name == b"xmlns" || name.starts_with(b"xmlns:") {
            if attribute.value.contains(&b'&') {
                return Err(disputed());
            }
        } else if attribute.key.local_name().as_ref() == b"ProcessContent" {
            return Err(disputed());
        }
    }
    Ok(())
}

/// The bytes of one unqualified attribute value inside `xml`.
fn attribute(xml: &[u8], start: usize, tag: &BytesStart<'_>, key: &[u8]) -> Result<Range<usize>> {
    let mut value = None;
    for attribute in tag.checked_attributes() {
        let attribute = attribute.map_err(|_| disputed())?;
        if attribute.key.local_name().as_ref() != key {
            continue;
        }
        if attribute.key.as_ref() != key || value.is_some() {
            return Err(disputed());
        }
        let offset = (attribute.value.as_ptr() as usize)
            .checked_sub(xml.as_ptr() as usize)
            .ok_or_else(disputed)?;
        let end = offset
            .checked_add(attribute.value.len())
            .ok_or_else(disputed)?;
        if offset <= start
            || end > start + 1 + tag.len()
            || xml.get(offset..end) != Some(attribute.value.as_ref())
            || offset == end
        {
            return Err(disputed());
        }
        value = Some(offset..end);
    }
    value.ok_or_else(disputed)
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
                direct(&tag)?;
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
                        let color = attribute(xml, at, &tag, key)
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
                            unqualified_attribute_value(&tag, b"name", tag.decoder())
                                .map_err(|_| ambiguous())?;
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
                            unqualified_attribute_value(&tag, b"typeface", tag.decoder())
                                .map_err(|_| ambiguous())?;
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
    let mut opening = BytesStart::from_content(
        std::str::from_utf8(tag.name().as_ref())
            .map_err(|_| ambiguous())?
            .to_owned(),
        tag.name().as_ref().len(),
    );
    for attribute in tag.checked_attributes() {
        let attribute = attribute.map_err(|_| ambiguous())?;
        if !matches!(attribute.key.as_ref(), b"val" | b"lastClr") {
            opening.push_attribute(attribute);
        }
    }
    opening.push_attribute(("val", rgb.as_str()));
    let mut text = String::from("<");
    text.push_str(std::str::from_utf8(&opening).map_err(|_| ambiguous())?);
    text.push_str(if xml[..end].ends_with(b"/>") {
        "/>"
    } else {
        ">"
    });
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

/// The values `xml` states directly, or nothing when the theme has no
/// unambiguous colour scheme.
#[must_use]
pub fn read(xml: &[u8]) -> Fields {
    palette(xml).unwrap_or_default().fields.reported()
}

/// Replace the given values, in the order of [`Fields`]. Returns the values
/// after the edit and the new markup, or no markup when nothing changes.
///
/// # Errors
/// Refuses a slot or typeface that the theme does not state directly.
pub fn rewrite(
    xml: &[u8],
    colors: &[Option<[u8; 3]>; 12],
    fonts: &[Option<String>; 4],
) -> Result<(Fields, Option<Vec<u8>>)> {
    let before = palette(xml)?;
    let mut expected = before.fields;
    let mut edits = Vec::new();
    for (i, color) in colors.iter().copied().enumerate() {
        let Some([r, g, b]) = color.filter(|_| color != expected.colors[i]) else {
            continue;
        };
        if expected.colors[i].is_none() {
            return Err(Error::Refused(
                "the selected theme colour needs direct RGB or an untransformed system colour with stored RGB",
            ));
        }
        expected.colors[i] = color;
        let rgb = format!("{r:02X}{g:02X}{b:02X}");
        edits.push(match &before.systems[i] {
            Some(span) => (span.clone(), system_rgb(&xml[span.clone()], rgb)?),
            None => (before.spans[i].clone(), rgb),
        });
    }
    let mut updated = (!edits.is_empty()).then(|| {
        let mut out = Vec::with_capacity(xml.len() + 64);
        let mut cursor = 0;
        // At most twelve edits, in the order of the document.
        while let Some(next) = (0..edits.len()).min_by_key(|&i| edits[i].0.start) {
            let (span, text) = edits.swap_remove(next);
            out.extend_from_slice(&xml[cursor..span.start]);
            out.extend_from_slice(text.as_bytes());
            cursor = span.end;
        }
        out.extend_from_slice(&xml[cursor..]);
        out
    });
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
        for ((face, requested), expected) in faces.into_iter().zip(fonts).zip(&mut expected.fonts) {
            if let Some(value) = requested {
                if expected.is_none() {
                    return Err(Error::Refused(
                        "the requested theme face has no typeface attribute",
                    ));
                }
                face.clone_from(value);
                *expected = Some(value.clone());
            }
        }
        let fonts = FontSet::new(source.name(), major, minor);
        updated = Some(codec::replace_typefaces(input, &fonts, limits)?);
    }
    Ok((expected.reported(), updated))
}
