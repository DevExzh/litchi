//! The two image references of a DrawingML picture. Office prefers the SVG
//! extension when present. Its parent blip carries the raster preview.

use std::ops::Range;

use litchi_core::xml::{ReaderOrigin, escape_xml};
use quick_xml::{NsReader, XmlVersion, events::Event, name::ResolveResult};

use crate::{relationships, xml::attributes::BytesStartExt as _};

pub const SVG: &str = "image/svg+xml";
const URI: &str = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}";
const NS: &[u8] = b"http://schemas.microsoft.com/office/drawing/2016/SVG/main";
pub const TRANSPARENT_PNG: &[u8] = b"\x89PNG\x0d\x0a\x1a\x0a\x00\x00\x00\x0dIHDR\x00\x00\x00\x01\x00\x00\x00\x01\x08\x06\x00\x00\x00\x1f\x15\xc4\x89\x00\x00\x00\x0bIDATx\xdac`\x00\x02\x00\x00\x05\x00\x01\xe9\xfa\xdc\xd8\x00\x00\x00\x00IEND\xaeB`\x82";

/// Only accept an SVG root in a complete, bounded XML document without a DTD.
pub fn svg_type(data: &[u8]) -> Option<(&'static str, &'static str)> {
    svg_root(data).map(|_| (SVG, "svg"))
}

/// Return the root for hosts that use the SVG's intrinsic size. The
/// publication audit bounds the entire source, including long path data.
/// Neither the audit nor the root reader resolves external resources.
pub fn svg_root(data: &[u8]) -> Option<quick_xml::events::BytesStart<'_>> {
    litchi_opc::source_backed::validate_imported_xml("image.svg", data).ok()?;
    let mut reader = NsReader::from_reader(data);
    loop {
        let (ns, event) = reader.read_resolved_event().ok()?;
        match event {
            Event::Start(tag) | Event::Empty(tag) => {
                if tag.local_name().as_ref() != b"svg"
                    || !matches!(ns, ResolveResult::Bound(n) if n.as_ref() == b"http://www.w3.org/2000/svg")
                {
                    return None;
                }
                return Some(tag);
            },
            Event::DocType(_) | Event::Eof => return None,
            Event::Text(t) if !t.as_ref().trim_ascii().is_empty() => return None,
            _ => {},
        }
    }
}

/// The caller supplies a package-generated relationship ID.
fn extension(id: &str, strict: bool) -> String {
    let (dml, rel) = namespaces(strict);
    let id = escape_xml(id);
    format!(
        r#"<a:ext xmlns:a="{dml}" uri="{URI}"><asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" xmlns:r="{rel}" r:embed="{id}"/></a:ext>"#
    )
}

/// A new blip binds the drawing and relationship namespaces itself.
pub fn extension_list(id: &str) -> String {
    let id = escape_xml(id);
    format!(
        r#"<a:extLst><a:ext uri="{URI}"><asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="{id}"/></a:ext></a:extLst>"#
    )
}

/// An extension list where a shape can use a nonstandard namespace prefix.
pub fn bound_list(id: &str, strict: bool) -> String {
    let dml = namespaces(strict).0;
    let extra = extension(id, strict);
    format!(r#"<a:extLst xmlns:a="{dml}">{extra}</a:extLst>"#)
}

fn namespaces(strict: bool) -> (&'static str, &'static str) {
    if strict {
        (
            "http://purl.oclc.org/ooxml/drawingml/main",
            "http://purl.oclc.org/ooxml/officeDocument/relationships",
        )
    } else {
        (
            "http://schemas.openxmlformats.org/drawingml/2006/main",
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
        )
    }
}

#[derive(Debug)]
struct Reference {
    id: String,
    value: Range<usize>,
}

/// The encoded value span belongs to the unchanged input, even when the ID
/// contains a character reference or uses an alternate namespace prefix.
fn reference(
    tag: &quick_xml::events::BytesStart<'_>,
    resolver: &quick_xml::name::NamespaceResolver,
    xml: &[u8],
    base: usize,
) -> Option<Option<Reference>> {
    let mut result = None;
    for attr in tag.checked_attributes() {
        let attr = attr.ok()?;
        let (ns, key) = resolver.resolve_attribute(attr.key);
        if key.as_ref() != b"embed"
            || !matches!(ns, ResolveResult::Bound(n) if n.as_ref() == relationships::TRANSITIONAL_NAMESPACE || n.as_ref() == relationships::STRICT_NAMESPACE)
        {
            continue;
        }
        let pos = (attr.value.as_ptr() as usize).checked_sub(xml.as_ptr() as usize)?;
        let value = pos..pos.checked_add(attr.value.len())?;
        if result.is_some() || xml.get(value.clone())? != attr.value.as_ref() {
            return None;
        }
        result = Some(Reference {
            value: value.start.checked_sub(base)?..value.end.checked_sub(base)?,
            id: attr
                .normalized_value(XmlVersion::Explicit1_0)
                .ok()?
                .into_owned(),
        });
    }
    Some(result)
}

/// Relationship IDs and edit positions of one displayed picture.
#[derive(Debug)]
pub struct Blip {
    raster: Option<Reference>,
    vector: Option<Reference>,
    extension: Option<Range<usize>>,
    list: Option<Range<usize>>,
    list_close: Option<usize>,
    tag: Range<usize>,
    close: usize,
}

impl Blip {
    pub fn raster(&self) -> Option<&str> {
        self.raster.as_ref().map(|r| r.id.as_str())
    }

    pub fn svg(&self) -> Option<&str> {
        self.vector.as_ref().map(|r| r.id.as_str())
    }

    /// Read only the direct SVG extension of the blip at the given byte
    /// offset. Resolve prefixes in the original part, including on ancestors.
    pub fn read(xml: &[u8], at: usize) -> Option<Self> {
        Self::read_in(xml, 0, at)
    }

    /// Keep offsets local to a paragraph while resolving ancestor bindings.
    pub fn read_in(xml: &[u8], base: usize, at: usize) -> Option<Self> {
        Self::scoped(xml, base, at, None)
    }

    /// With the blip's inherited bindings, start at its opening tag. The
    /// offsets still refer to the same XML as the caller's other edits.
    pub fn scoped(
        xml: &[u8],
        base: usize,
        at: usize,
        scope: Option<&quick_xml::name::NamespaceResolver>,
    ) -> Option<Self> {
        let target = base.checked_add(at)?;
        let skip = if scope.is_some() { target } else { 0 };
        let input = xml.get(skip..)?;
        let mut reader = NsReader::from_reader(input);
        if let Some(scope) = scope {
            reader.resolver_mut().clone_from(scope);
        }
        let origin = ReaderOrigin::of(input);
        let mut depth = 0usize;
        let mut source = Self {
            raster: None,
            vector: None,
            extension: None,
            list: None,
            list_close: None,
            tag: at..at,
            close: at,
        };
        let mut list = false;
        let mut svg = false;
        loop {
            let start = skip + origin.offset(reader.buffer_position())?;
            let event = reader.read_event().ok()?;
            let end = skip + origin.offset(reader.buffer_position())?;
            if start < target && !matches!(event, Event::Eof) {
                continue;
            }
            let (start, end) = (start.checked_sub(base)?, end.checked_sub(base)?);
            let empty = matches!(event, Event::Empty(_));
            match event {
                Event::Start(tag) | Event::Empty(tag) => {
                    let local = tag.local_name();
                    let (ns, _) = reader.resolver().resolve_element(tag.name());
                    let dml = matches!(&ns, ResolveResult::Bound(n) if n.as_ref() == namespaces(false).0.as_bytes() || n.as_ref() == namespaces(true).0.as_bytes());
                    if depth == 0 {
                        if start != at || local.as_ref() != b"blip" || !dml {
                            return None;
                        }
                        source.tag.end = end;
                    } else if depth == 1 && dml && local.as_ref() == b"extLst" {
                        source.list.replace(start..end).is_none().then_some(())?;
                        list = !empty;
                    } else if depth == 2
                        && list
                        && dml
                        && local.as_ref() == b"ext"
                        && tag.try_get_attribute("uri").ok()?.and_then(|a| {
                            a.normalized_value(XmlVersion::Explicit1_0)
                                .ok()
                                .map(|v| v.trim().eq_ignore_ascii_case(URI))
                        }) == Some(true)
                    {
                        if empty || source.extension.replace(start..end).is_some() {
                            return None;
                        }
                        svg = true;
                    }
                    if depth == 0 || (depth == 3 && svg) {
                        if depth == 3
                            && (local.as_ref() != b"svgBlip"
                                || !matches!(ns, ResolveResult::Bound(n) if n.as_ref() == NS)
                                || source.vector.is_some())
                        {
                            return None;
                        }
                        let reference = reference(&tag, reader.resolver(), xml, base)?;
                        if depth == 0 {
                            source.raster = reference;
                        } else {
                            source.vector = Some(reference?);
                        }
                    }
                    if !empty {
                        depth += 1;
                    }
                },
                Event::End(_) => {
                    depth = depth.checked_sub(1)?;
                    match depth {
                        0 => source.close = start,
                        1 if list => {
                            source.list_close = Some(start);
                            list = false;
                        },
                        2 if svg => {
                            source.extension.as_mut()?.end = end;
                            svg = false;
                        },
                        _ => {},
                    }
                },
                Event::Eof | Event::DocType(_) => return None,
                _ => continue,
            }
            if depth == 0 {
                return (source.extension.is_some() == source.vector.is_some()
                    && (source.raster.is_some() || source.vector.is_some()))
                .then_some(source);
            }
        }
    }

    /// Splice only the reference values and the SVG extension, retaining
    /// other extensions, effects, crop and all surrounding drawing markup.
    pub fn replace(&self, xml: &[u8], raster: &str, svg: Option<&str>, strict: bool) -> Vec<u8> {
        // The preview reference precedes the optional extension in source
        // order. Copy the intervening producer markup just once.
        let raster = escape_xml(raster);
        let first = if let Some(old) = &self.raster {
            (old.value.clone(), raster)
        } else {
            // An SVG-only picture may already use img for other attributes.
            // Choose a prefix absent from the entire blip, including its children.
            let body = &xml[self.tag.start..self.close];
            let mut prefix = String::from("img");
            for (start, name) in body.windows(3).enumerate() {
                if name != b"img" {
                    continue;
                }
                let suffix = body[start + 3..].iter().take_while(|&&b| b == b'x').count();
                while prefix.len() <= 3 + suffix {
                    prefix.push('x');
                }
            }
            let rel = namespaces(strict).1;
            let at = self.tag.end - 1;
            (
                at..at,
                format!(r#" xmlns:{prefix}="{rel}" {prefix}:embed="{raster}""#),
            )
        };
        let second = match (&self.vector, svg) {
            (Some(old), Some(id)) => Some((old.value.clone(), escape_xml(id))),
            (_, None) => self.extension.clone().map(|range| (range, String::new())),
            (None, Some(id)) => {
                let extra;
                let mut end = self.close;
                let parent = if let Some(list) = &self.list {
                    extra = extension(id, strict);
                    end = self.list_close.unwrap_or(list.end);
                    list
                } else {
                    extra = bound_list(id, strict);
                    &self.tag
                };
                if xml[parent.clone()].ends_with(b"/>") {
                    let name = xml[parent.start + 1..parent.end - 2]
                        .split(u8::is_ascii_whitespace)
                        .next()
                        .unwrap_or_default();
                    let expanded = format!(">{extra}</{}>", String::from_utf8_lossy(name));
                    Some((parent.end - 2..parent.end, expanded))
                } else {
                    Some((end..end, extra))
                }
            },
        };
        let mut out = Vec::with_capacity(
            xml.len() + first.1.len() + second.as_ref().map_or(0, |(_, text)| text.len()),
        );
        let (span, text) = first;
        out.extend_from_slice(&xml[..span.start]);
        out.extend_from_slice(text.as_bytes());
        let mut at = span.end;
        if let Some((span, text)) = second {
            out.extend_from_slice(&xml[at..span.start]);
            out.extend_from_slice(text.as_bytes());
            at = span.end;
        }
        out.extend_from_slice(&xml[at..]);
        out
    }
}
