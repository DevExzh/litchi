//! Source-preserving picture edits. Only the selected anchor's direct picture
//! owns these properties. Other anchors can share its click relationship.

mod effects;
mod media;
pub use media::{add_preview, replace_source, replace_source_by_id};
pub(super) mod source;
pub use effects::{Effects, Gradient};

use std::collections::HashSet;
use std::ops::Range;

use litchi_core::xml::ReaderOrigin;
use litchi_drawingml::lexical;
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use litchi_opc::{Relationships, constants::relationship_type as rt};
use quick_xml::{
    NsReader,
    events::{BytesStart, Event},
    name::ResolveResult,
};

use super::{ElementKind, Error, Limits, Result, invalid, object_kind};

const XDR: &str = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
const STRICT_XDR: &str = "http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing";
const DML: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
const STRICT_DML: &str = "http://purl.oclc.org/ooxml/drawingml/main";
const STRICT_REL: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships";
const DECORATIVE: &str = "http://schemas.microsoft.com/office/drawing/2017/decorative";
const EXT: &str = "{C183D7F6-B498-43B3-948B-1728B52AA6E4}";

/// Partial assignments to a picture. Unspecified fields retain their source bytes.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
#[non_exhaustive]
pub struct PictureFormat {
    /// Left, top, right and bottom crop in thousandths of one percent.
    pub crop: [Option<i32>; 4],
    /// Fixed alpha modulation in thousandths of one percent.
    pub opacity: Option<i32>,
    /// Whether assistive technology should skip the picture.
    pub decorative: Option<bool>,
    /// Individual entries of the direct effect list.
    pub effects: Option<Box<Effects>>,
    /// External click target, or `Some(None)` to remove the link.
    pub hyperlink: Option<Option<String>>,
}

pub(super) fn read_crop(tag: &BytesStart<'_>) -> Result<Option<[i32; 4]>> {
    let mut sides = None;
    for (i, key) in [b"l", b"t", b"r", b"b"].into_iter().enumerate() {
        if let Some(v) = lexical::attribute(tag, key, tag.decoder())? {
            sides.get_or_insert([0; 4])[i] = lexical::percentage(&v)?;
        }
    }
    Ok(sides)
}

pub(super) fn read_opacity(tag: &BytesStart<'_>) -> Option<i32> {
    let value = lexical::attribute(tag, b"amt", tag.decoder()).ok()??;
    lexical::percentage_in(&value, 0, 100_000).ok()
}

pub(super) fn click_id(tag: &BytesStart<'_>) -> Option<String> {
    let attr = litchi_ooxml_common::xml::attributes::first_wins(tag)
        .flatten()
        .find(|a| a.key.local_name().as_ref() == b"id" && a.key.prefix().is_some())?;
    Some(lexical::string(&attr, tag.decoder()).ok()?.into_owned())
}

type Edits = Vec<(Range<usize>, String)>;

fn ambiguous() -> Error {
    Error::ProtectedPaint(
        "edit_drawing",
        "ambiguous drawing markup or click relationship",
    )
}

struct Tag<'a> {
    tag: BytesStart<'a>,
    foreign: bool,
    start: usize,
    open: usize,
    close: usize,
    end: usize,
}

impl Tag<'_> {
    // Expand an empty parent only if it actually gains children.
    fn insert(&self, edits: &mut Edits, at: usize, child: String) -> Result<()> {
        if self.close == self.end {
            let name = self.tag.name();
            let name = std::str::from_utf8(name.as_ref()).map_err(|_| ambiguous())?;
            edits.push((self.end - 2..self.end, format!(">{child}</{name}>")));
        } else {
            edits.push((at..at, child));
        }
        Ok(())
    }

    // The caller supplies only numbers, flags or a relationship ID.
    fn set(&self, edits: &mut Edits, name: &str, value: String) -> Result<()> {
        for attr in self.tag.checked_attributes() {
            let attr = attr.map_err(|_| ambiguous())?;
            if attr.key.local_name().as_ref() != name.as_bytes() {
                continue;
            }
            if (name == "id") != attr.key.prefix().is_some() {
                return Err(ambiguous());
            }
            let offset = (attr.value.as_ptr() as usize)
                .checked_sub(self.tag.as_ptr() as usize)
                .ok_or_else(ambiguous)?;
            if self.tag.get(offset..offset + attr.value.len()) != Some(attr.value.as_ref()) {
                return Err(ambiguous());
            }
            let start = self.start + 1 + offset;
            edits.push((start..start + attr.value.len(), value));
            return Ok(());
        }
        let at = self.start + 1 + self.tag.name().as_ref().len();
        edits.push((at..at, format!(" {name}=\"{value}\"")));
        Ok(())
    }
}

/// Format one top-level picture, returning the changed drawing and, only for a
/// link edit, its new relationship collection.
///
/// # Errors
/// Refuses an ambiguous owner, invalid values or a drawing exceeding its limits.
pub fn format_picture(
    xml: &[u8],
    rels: &Relationships,
    index: usize,
    change: &PictureFormat,
    limits: &Limits,
) -> Result<Option<(Vec<u8>, Option<Relationships>)>> {
    if change
        .effects
        .as_ref()
        .is_some_and(|fx| fx.gradient.is_some())
    {
        return Err(invalid("a gradient fill requires a shape"));
    }
    format_object(xml, rels, ElementKind::Picture, index, change, limits)
}

/// Set the direct fill, effects or external click target on one top-level shape.
///
/// # Errors
/// Refuses ambiguous markup, picture-only assignments or a drawing over its limits.
pub fn format_shape(
    xml: &[u8],
    rels: &Relationships,
    index: usize,
    change: &PictureFormat,
    limits: &Limits,
) -> Result<Option<(Vec<u8>, Option<Relationships>)>> {
    if change.crop.iter().any(Option::is_some)
        || change.opacity.is_some()
        || change.decorative.is_some()
    {
        return Err(ambiguous());
    }
    format_object(xml, rels, ElementKind::Shape, index, change, limits)
}

fn format_object(
    xml: &[u8],
    rels: &Relationships,
    kind: ElementKind,
    index: usize,
    change: &PictureFormat,
    limits: &Limits,
) -> Result<Option<(Vec<u8>, Option<Relationships>)>> {
    let limits = limits.validate()?;
    limits.drawing_bytes(xml.len())?;
    let Picture {
        slots,
        current,
        shared,
        dml,
        rel,
        link_type,
    } = locate(
        xml,
        kind,
        Selection::Ordinal(index),
        change.hyperlink.as_ref().map(|_| rels),
        change.effects.as_deref(),
        limits,
    )
    .map_err(|e| match e {
        Error::Invalid(_) | Error::ProtectedPaint("edit_drawing", _)
            if change.effects.is_some() || change.hyperlink.is_some() =>
        {
            Error::ProtectedPaint(
                "effects",
                "the selected drawing has ambiguous or alternate markup",
            )
        },
        _ => e,
    })?;
    let get = |slot: usize| {
        slots[slot].as_ref().ok_or_else(|| {
            if change.effects.is_some() || change.hyperlink.is_some() {
                Error::ProtectedPaint(
                    "effects",
                    "the selected drawing lacks an identity or image reference",
                )
            } else {
                ambiguous()
            }
        })
    };

    if kind == ElementKind::Picture {
        get(BLIP)?;
    }
    let identity = get(IDENTITY)?;
    let mut edits = Vec::new();
    let percent = |v: i32| {
        if dml == DML {
            v.to_string()
        } else {
            format!("{}%", f64::from(v) / 1000.0)
        }
    };
    if change.crop.iter().any(Option::is_some) {
        let blip = get(BLIP)?;
        let current = match slots[CROP]
            .as_ref()
            .map(|rect| read_crop(&rect.tag))
            .transpose()
        {
            Ok(crop) => crop.flatten(),
            Err(_) if change.crop.iter().all(Option::is_some) => None,
            Err(_) => {
                return Err(Error::ProtectedPaint(
                    "crop",
                    "the current crop is unreadable, set all four edges",
                ));
            },
        };
        let mut edges = current.unwrap_or_default();
        let mut attrs = String::new();
        for ((edge, new), key) in edges.iter_mut().zip(change.crop).zip(["l", "t", "r", "b"]) {
            if let Some(v) = new
                && (v != *edge || current.is_none())
            {
                *edge = v;
                if let Some(tag) = &slots[CROP] {
                    tag.set(&mut edits, key, percent(v))?;
                } else {
                    attrs.push_str(&format!(" {key}=\"{}\"", percent(v)));
                }
            }
        }
        if !attrs.is_empty() {
            edits.push((
                blip.end..blip.end,
                format!("<a:srcRect xmlns:a=\"{dml}\"{attrs}/>"),
            ));
        }
        let [l, t, r, b] = edges.map(i64::from);
        if !edits.is_empty() && (l + r >= 100_000 || t + b >= 100_000) {
            return Err(Error::InvalidValue(
                "opposite crop edges must leave some of the picture visible",
            ));
        }
    }
    if let Some(v) = change.opacity
        && slots[ALPHA].as_ref().and_then(|tag| read_opacity(&tag.tag)) != Some(v)
    {
        if !(0..=100_000).contains(&v) {
            return Err(invalid("invalid picture opacity"));
        }
        if let Some(tag) = &slots[ALPHA] {
            tag.set(&mut edits, "amt", percent(v))?;
        } else {
            let blip = get(BLIP)?;
            blip.insert(
                &mut edits,
                blip.open,
                format!("<a:alphaModFix xmlns:a=\"{dml}\" amt=\"{}\"/>", percent(v)),
            )?;
        }
    }
    if let Some(fx) = &change.effects {
        fx.edit(xml, &current, &slots, dml, &mut edits)
            .map_err(|e| match e {
                Error::Invalid(_) => Error::ProtectedPaint(
                    "effects",
                    "the selected drawing has ambiguous paint markup",
                ),
                _ => e,
            })?;
    }
    let mut relationships = None;
    let mut click = String::new();
    if let Some(target) = &change.hyperlink {
        let old = slots[CLICK].as_ref().and_then(|tag| click_id(&tag.tag));
        let current = old.as_deref().and_then(|id| rels.get(id));
        if target.as_deref() != current.map(|r| r.target_ref())
            || (target.is_none() && slots[CLICK].is_some())
        {
            if current.is_some_and(|r| !matches!(r.reltype(), rt::HYPERLINK | rt::STRICT_HYPERLINK))
            {
                return Err(Error::ProtectedPaint(
                    "hyperlink",
                    "the click ID refers to a non-hyperlink relationship",
                ));
            }
            if let Some(tag) = &slots[CLICK] {
                if lexical::attribute(&tag.tag, b"action", tag.tag.decoder())?
                    .is_some_and(|v| !v.is_empty())
                {
                    return Err(Error::ProtectedPaint(
                        "hyperlink",
                        "the drawing has a click action that cannot be replaced or removed",
                    ));
                }
                if target.is_none() && !xml[tag.open..tag.close].iter().all(u8::is_ascii_whitespace)
                {
                    return Err(Error::ProtectedPaint(
                        "hyperlink",
                        "clearing the drawing link would discard its child content",
                    ));
                }
                if target.is_some() && old.is_none() {
                    return Err(Error::ProtectedPaint(
                        "hyperlink",
                        "the drawing link has no relationship ID, clear it before replacing it",
                    ));
                }
            }
            let mut updated = rels.clone();
            if let Some(url) = target {
                if url.trim().is_empty()
                    || url.trim().starts_with('#')
                    || url
                        .chars()
                        .any(|c| c.is_control() || matches!(c, '\u{fffe}' | '\u{ffff}'))
                {
                    return Err(invalid("a drawing hyperlink needs an external target"));
                }
                let id = updated.get_or_add_ext_rel(link_type, url);
                if let Some(tag) = &slots[CLICK] {
                    tag.set(&mut edits, "id", lexical::escape_attribute(&id))?;
                } else {
                    click = format!(
                        "<a:hlinkClick xmlns:a=\"{dml}\" xmlns:r=\"{rel}\" r:id=\"{}\"/>",
                        lexical::escape_attribute(&id)
                    );
                }
            } else if let Some(tag) = &slots[CLICK] {
                edits.push((tag.start..tag.end, String::new()));
            }
            if let Some(link) = current
                && !shared
            {
                updated.remove(link.r_id());
            }
            relationships = Some(updated);
        }
    }
    let mut tail = String::new();
    if let Some(flag) = change.decorative
        && flag
            != slots[FLAG]
                .as_ref()
                .is_some_and(|tag| super::decorative(&tag.tag))
    {
        if let Some(tag) = &slots[FLAG] {
            tag.set(&mut edits, "val", u8::from(flag).to_string())?;
        } else if slots[EXTENSION].is_some() {
            return Err(ambiguous());
        } else {
            let ext = format!(
                r#"<a:ext xmlns:a="{dml}" uri="{EXT}"><adec:decorative xmlns:adec="{DECORATIVE}" val="1"/></a:ext>"#
            );
            if let Some(list) = &slots[LIST] {
                list.insert(&mut edits, list.close, ext)?;
            } else {
                tail = format!(r#"<a:extLst xmlns:a="{dml}">{ext}</a:extLst>"#);
            }
        }
    }
    // A self-closing or explicitly empty cNvPr has one insertion point.
    // The click always precedes the extension list.
    if identity.open == identity.close {
        click.push_str(&tail);
    } else if !tail.is_empty() {
        edits.push((identity.close..identity.close, tail));
    }
    if !click.is_empty() {
        identity.insert(&mut edits, identity.open, click)?;
    }
    if edits.is_empty() {
        return Ok(None);
    }
    edits.sort_by_key(|(range, _)| range.start);
    let length = edits.iter().try_fold(xml.len(), |len, (span, text)| {
        len.checked_sub(span.len())
            .and_then(|n| n.checked_add(text.len()))
            .ok_or_else(ambiguous)
    })?;
    limits.drawing_bytes(length)?;
    let mut out = Vec::with_capacity(length);
    let mut cursor = 0;
    for (range, text) in edits {
        out.extend_from_slice(xml.get(cursor..range.start).ok_or_else(ambiguous)?);
        out.extend_from_slice(text.as_bytes());
        cursor = range.end;
    }
    out.extend_from_slice(xml.get(cursor..).ok_or_else(ambiguous)?);
    Ok(Some((out, relationships)))
}

const PIC: usize = 0;
const NV: usize = 1;
const IDENTITY: usize = 2;
const FILL: usize = 3;
const BLIP: usize = 4;
const CROP: usize = 5;
const ALPHA: usize = 6;
const CLICK: usize = 7;
const LIST: usize = 8;
const FLAG: usize = 9;
const EXTENSION: usize = 10;
const PROPS: usize = 11;
const PAINT: usize = 12;
const LINE: usize = 13;
const LIST_FX: usize = 14;
const DAG: usize = 15;
const SCENE: usize = 16;
const FIRST_EFFECT: usize = 19;
const OTHER: usize = FIRST_EFFECT + 8;

struct Picture<'a> {
    slots: [Option<Tag<'a>>; OTHER],
    current: Effects,
    shared: bool,
    dml: &'static str,
    rel: &'static str,
    link_type: &'static str,
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum Selection {
    Ordinal(usize),
    DrawingId(u32),
}

// Match expanded names within the selected anchor. Count references throughout
// the part, including extensions and objects that have no public projection.
fn locate<'a>(
    xml: &'a [u8],
    target: ElementKind,
    selection: Selection,
    links: Option<&Relationships>,
    effects: Option<&Effects>,
    limits: Limits,
) -> Result<Picture<'a>> {
    // Borrow IDs from the relationship table, keeping at most one per
    // hyperlink even when an extension repeats a reference many times.
    let mut other_links = HashSet::new();
    let mut anchors = 0;
    let mut matched = 0;
    let mut current = Effects::default();
    let inspect = effects.is_some();
    let mut valid_anchor = false;
    let mut seen_object = false;
    let mut selected = false;
    let mut candidate = false;
    let mut found = false;
    let mut slots: [Option<Tag<'_>>; OTHER] = Default::default();
    let mut has_id = false;
    let mut reader = NsReader::from_reader(xml);
    let origin = ReaderOrigin::of(xml);
    let mut stack: Vec<usize> = Vec::new();
    let mut dml = DML;
    let mut xdr = XDR;
    let mut rel = super::RELATIONSHIP_NS;
    let mut link_type = rt::HYPERLINK;
    loop {
        let pos = reader.buffer_position();
        let event = reader.read_event().map_err(|_| ambiguous())?;
        let start = origin.offset(pos).ok_or_else(ambiguous)?;
        let empty = matches!(event, Event::Empty(_));
        let tag = match event {
            Event::Start(tag) | Event::Empty(tag) => tag,
            Event::End(_) => {
                let slot = stack.pop().ok_or_else(ambiguous)?;
                if selected && let Some(t) = slots.get_mut(slot).and_then(Option::as_mut) {
                    t.close = start;
                    t.end = origin
                        .offset(reader.buffer_position())
                        .ok_or_else(ambiguous)?;
                }
                continue;
            },
            Event::Eof => break,
            _ => continue,
        };
        if inspect && stack.len() <= 5 && tag.attributes_raw().contains(&b'&') {
            source::resolve_paint_bindings(reader.resolver_mut(), &tag).map_err(|_| ambiguous())?;
        }
        let uri = match reader.resolver().resolve_element(tag.name()).0 {
            ResolveResult::Bound(ns) => ns.into_inner(),
            _ => b"".as_slice(),
        };
        if stack.is_empty() && uri == STRICT_XDR.as_bytes() {
            xdr = STRICT_XDR;
            dml = STRICT_DML;
            rel = STRICT_REL;
            link_type = rt::STRICT_HYPERLINK;
        }
        if stack.is_empty() && (uri != xdr.as_bytes() || tag.local_name().as_ref() != b"wsDr") {
            return Err(ambiguous());
        }
        let mut slot = OTHER;
        if stack.len() == 1 {
            anchors += 1;
            limits.elements(anchors)?;
            selected = false;
            candidate = false;
            seen_object = false;
            valid_anchor = uri == xdr.as_bytes()
                && matches!(
                    tag.local_name().as_ref(),
                    b"oneCellAnchor" | b"twoCellAnchor" | b"absoluteAnchor"
                );
        } else if stack.len() == 2
            && let Some(kind) = object_kind(tag.local_name().as_ref())
        {
            if !seen_object && kind == target {
                selected = selection == Selection::Ordinal(matched);
                candidate = matches!(selection, Selection::DrawingId(_))
                    && valid_anchor
                    && uri == xdr.as_bytes();
                matched += 1;
                if selected && (!valid_anchor || uri != xdr.as_bytes()) {
                    return Err(ambiguous());
                }
            } else if selected && (inspect || target == ElementKind::Shape || candidate) {
                return Err(ambiguous());
            } else {
                candidate = false;
            }
            seen_object = true;
        }
        // A picture's non-visual ID precedes its fill. For an ID lookup,
        // track only the direct identity path until that ID matches.
        if candidate && !selected && uri == xdr.as_bytes() {
            slot = match (stack.len(), stack.last(), tag.local_name().as_ref()) {
                (2, _, b"pic") => PIC,
                (3, Some(&PIC), b"nvPicPr") => NV,
                (4, Some(&NV), b"cNvPr") => {
                    let id = super::attribute(&tag, b"id").and_then(|s| s.parse::<u32>().ok());
                    if id.is_some_and(|id| id != 0 && selection == Selection::DrawingId(id)) {
                        if found {
                            return Err(ambiguous());
                        }
                        found = true;
                        selected = true;
                    }
                    IDENTITY
                },
                _ => OTHER,
            };
        }
        if selected {
            let parent = stack.last().copied().unwrap_or(OTHER);
            let local = tag.local_name();
            slot = match (parent, local.as_ref()) {
                (_, b"pic" | b"sp") if stack.len() == 2 && uri == xdr.as_bytes() => PIC,
                (PIC, b"nvPicPr" | b"nvSpPr") if uri == xdr.as_bytes() => NV,
                (PIC, b"spPr") if inspect && uri == xdr.as_bytes() => PROPS,
                (PROPS | LIST_FX, name) if uri == dml.as_bytes() => effects::slot(parent, name),
                (NV, b"cNvPr") if uri == xdr.as_bytes() => IDENTITY,
                (PIC, b"blipFill") if uri == xdr.as_bytes() => FILL,
                (FILL, b"blip") if uri == dml.as_bytes() => BLIP,
                (FILL, b"srcRect") if uri == dml.as_bytes() => CROP,
                (BLIP, b"alphaModFix") if uri == dml.as_bytes() => ALPHA,
                (IDENTITY, b"hlinkClick") if uri == dml.as_bytes() => CLICK,
                (IDENTITY, b"extLst") if uri == dml.as_bytes() => LIST,
                (LIST, b"ext")
                    if uri == dml.as_bytes()
                        && lexical::attribute(&tag, b"uri", tag.decoder())?.as_deref()
                            == Some(EXT) =>
                {
                    EXTENSION
                },
                (EXTENSION, b"decorative") if uri == DECORATIVE.as_bytes() => FLAG,
                (_, b"AlternateContent" | b"decorative" | b"hlinkClick")
                | (FILL, b"srcRect")
                | (BLIP, b"alphaModFix") => return Err(ambiguous()),
                _ => OTHER,
            };
        }
        let mut foreign = uri != dml.as_bytes();
        for attr in tag.checked_attributes() {
            let attr = attr.map_err(|_| ambiguous())?;
            foreign |= attr.key.prefix().is_some() && attr.key.as_namespace_binding().is_none();
            if slot != CLICK && (links.is_none() || attr.key.prefix().is_none()) {
                continue;
            }
            let (ns, key) = reader.resolver().resolve_attribute(attr.key);
            let relationship = if let ResolveResult::Bound(n) = ns {
                // NsReader retains references in namespace declarations. A
                // second use of the same relationship can have an aliased prefix.
                if n.as_ref().contains(&b'&') {
                    let uri = lexical::spanned_string(n.as_ref())?;
                    uri == STRICT_REL || uri == super::RELATIONSHIP_NS
                } else {
                    n.as_ref() == STRICT_REL.as_bytes()
                        || n.as_ref() == super::RELATIONSHIP_NS.as_bytes()
                }
            } else {
                false
            };
            if slot == CLICK && key.as_ref() == b"id" {
                if !relationship || std::mem::replace(&mut has_id, true) {
                    return Err(ambiguous());
                }
            } else if relationship
                && let Some(links) = links
                && let Some(link) = links.get(&lexical::string(&attr, tag.decoder())?)
                && matches!(link.reltype(), rt::HYPERLINK | rt::STRICT_HYPERLINK)
            {
                other_links.insert(link.r_id());
            }
        }
        // Replacing one paint must not discard extension markup nested
        // inside it. Unrelated effects are still editable.
        if inspect && selected && foreign {
            for &owner in stack.iter().skip(4).take(2) {
                if (owner == PAINT || (FIRST_EFFECT..OTHER).contains(&owner))
                    && let Some(tag) = &mut slots[owner]
                {
                    tag.foreign = true;
                }
            }
        }
        if slot == PAINT || (FIRST_EFFECT..OTHER).contains(&slot) {
            current.read(
                &tag,
                &reader,
                empty,
                effects.map_or(effects::color, Effects::projector),
            );
        }
        if selected && let Some(entry) = slots.get_mut(slot) {
            let open = origin
                .offset(reader.buffer_position())
                .ok_or_else(ambiguous)?;
            if slot == LIST_FX && entry.is_some() {
                return Err(Error::UnsupportedEffect);
            }
            if entry
                .replace(Tag {
                    tag,
                    foreign,
                    start,
                    open,
                    close: open,
                    end: open,
                })
                .is_some()
            {
                return Err(ambiguous());
            }
        }
        if !empty {
            if stack.len() >= crate::shape::MAX_XML_DEPTH {
                return Err(ambiguous());
            }
            stack.push(slot);
        }
    }

    if !stack.is_empty() || (matches!(selection, Selection::DrawingId(_)) && !found) {
        return Err(ambiguous());
    }
    let shared = slots[CLICK]
        .as_ref()
        .and_then(|tag| click_id(&tag.tag))
        .is_some_and(|id| other_links.contains(id.as_str()));
    Ok(Picture {
        slots,
        current,
        shared,
        dml,
        rel,
        link_type,
    })
}

#[cfg(test)]
mod tests;
