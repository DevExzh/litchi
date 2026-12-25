//! Impress stroke presets. Match the definition, since the resource name
//! can be localized or refer to a different pattern in another document.

use super::{marker, stroke_dash as dash};
use crate::core::{
    AuthoredXmlFragment, OwnedPackage, ResolvedReader, XmlSourcePart, XmlSplicePublication,
    XmlStreamLimits, private::XmlOffsets,
};
use crate::drawing::GraphicAttribute as Attr;
use crate::namespace::{DRAWNS, OFFICENS, SVGNS};
use litchi_core::{Error, Result};
use quick_xml::{
    XmlVersion,
    events::{BytesStart, Event},
    name::{QName, ResolveResult},
};
use std::{collections::HashMap, ops::Range};

// Positive indices follow DrawingML preset order. Zero denotes a solid
// stroke or no marker and needs no resource. Dash lengths are percentages
// of the line width, with one long segment followed by zero to two dots.
static DASHES: &[(&str, u16, u16, u32)] = &[
    ("LitchiDot", 100, 300, 0),
    ("LitchiDash", 400, 300, 0),
    ("LitchiLongDash", 800, 300, 0),
    ("LitchiDashDot", 400, 300, 1),
    ("LitchiLongDashDot", 800, 300, 1),
    ("LitchiLongDashDotDot", 800, 300, 2),
    ("LitchiSysDash", 300, 100, 0),
    ("LitchiSysDot", 100, 100, 0),
    ("LitchiSysDashDot", 300, 100, 1),
    ("LitchiSysDashDotDot", 300, 100, 2),
];

static MARKERS: &[(&str, i64, &str)] = &[
    ("LitchiTriangle", 300, "M150 0l150 300h-300z"),
    ("LitchiStealth", 300, "M150 0l150 300-150-120-150 120z"),
    ("LitchiDiamond", 300, "M150 0l150 150-150 150-150-150z"),
    (
        "LitchiOval",
        300,
        "M150 0l75 21 54 54 21 75-21 75-54 54-75 21-75-21-54-54-21-75 21-75 54-54z",
    ),
    (
        "LitchiArrow",
        350,
        "M175 0l175 274-76 76-49-75v75h-101v-75l-49 75-75-76z",
    ),
];

// Project only the fields that identify a preset. Ignore producer extensions
// and local namespace bindings without rejecting the other definitions.
fn identify(
    reader: &ResolvedReader<'_>,
    tag: &BytesStart<'_>,
    marker: bool,
) -> Option<(String, Option<usize>)> {
    let mut name = None;
    let mut rect = true;
    let mut counts = [None, None];
    let mut lengths = [None, None, None];
    let mut view = None;
    let mut path = None;
    for attr in tag.attributes() {
        let attr = attr.ok()?;
        let (ResolveResult::Bound(ns), local) = reader.resolver().resolve_attribute(attr.key)
        else {
            continue;
        };
        let value = attr
            .decoded_and_normalized_value(XmlVersion::Explicit1_0, reader.decoder())
            .ok()?;
        let percent = || value.strip_suffix('%')?.parse::<f64>().ok();
        if ns.as_ref() == DRAWNS.as_bytes() {
            match local.as_ref() {
                b"name" if value.len() <= 65536 => name = Some(value.into_owned()),
                b"style" => rect = value == "rect",
                b"dots1" => counts[0] = value.parse::<u32>().ok(),
                b"dots2" => counts[1] = value.parse::<u32>().ok(),
                b"dots1-length" => lengths[0] = percent(),
                b"dots2-length" => lengths[1] = percent(),
                b"distance" => lengths[2] = percent(),
                _ => {},
            }
        } else if ns.as_ref() == SVGNS.as_bytes() {
            match local.as_ref() {
                b"viewBox" => view = value.parse::<marker::ViewBox>().ok(),
                b"d" if value.len() < 128 => path = Some(value.into_owned()),
                _ => {},
            }
        }
    }
    let index = if marker {
        if view == Some(marker::ViewBox::new(0, 0, 20, 30))
            && matches!(
                path.as_deref(),
                Some("M10 0l-10 30h20z" | "m10 0-10 30h20z")
            )
        {
            Some(0)
        } else {
            MARKERS.iter().position(|&(_, size, d)| {
                view == Some(marker::ViewBox::new(0, 0, size, size)) && path.as_deref() == Some(d)
            })
        }
    } else {
        DASHES.iter().position(|&(_, len, gap, n)| {
            rect && counts[0] == Some(1)
                && counts[1].unwrap_or(0) == n
                && lengths[0] == Some(f64::from(len))
                && lengths[2] == Some(f64::from(gap))
                && (n == 0 || lengths[1] == Some(100.))
        })
    };
    Some((name?, index))
}

/// Named line resources and the insertion point in an ODF styles part.
#[derive(Debug, Default)]
pub struct Outline {
    names: [HashMap<String, Option<usize>>; 2],
    insertion: Range<usize>,
    writable: bool,
    standalone: bool,
}

impl Outline {
    /// Index only the direct children of the common styles container.
    /// Malformed definitions do not hide other readable presets.
    pub fn read(xml: &str) -> Option<Self> {
        let mut reader =
            ResolvedReader::from_xml(xml, XmlStreamLimits::owner_default_value()).ok()?;
        let offsets = XmlOffsets::new(xml);
        let mut out = Self {
            writable: true,
            ..Self::default()
        };
        let mut aggregate = 0usize;
        let mut depth = 0usize;
        let mut inside = false;
        loop {
            let start = offsets.position(reader.buffer_position()).ok()?;
            let (ns, event) = reader.read_resolved_event().ok()?;
            let empty = matches!(event, Event::Empty(_));
            match event {
                Event::Start(tag) | Event::Empty(tag) => {
                    if depth == 1
                        && tag.local_name().as_ref() == b"styles"
                        && ns
                            == ResolveResult::Bound(quick_xml::name::Namespace(OFFICENS.as_bytes()))
                    {
                        let bound = |name, uri: &str| {
                            let ns = reader.resolver().resolve_attribute(QName(name)).0;
                            matches!(ns, ResolveResult::Bound(n) if n.as_ref() == uri.as_bytes())
                        };
                        out.standalone = !bound(b"draw:name", DRAWNS) || !bound(b"svg:d", SVGNS);
                        if empty {
                            out.insertion =
                                start..offsets.position(reader.buffer_position()).ok()?;
                            return Some(out);
                        }
                        inside = true;
                    } else if inside
                        && depth == 2
                        && matches!(ns, ResolveResult::Bound(n) if n.as_ref() == DRAWNS.as_bytes())
                    {
                        let kind = match tag.local_name().as_ref() {
                            b"stroke-dash" => 0,
                            b"marker" => 1,
                            _ => {
                                depth += usize::from(!empty);
                                continue;
                            },
                        };
                        if out.names[kind].len() >= 65536 {
                            return None;
                        }
                        if let Some((name, index)) = identify(&reader, &tag, kind == 1) {
                            aggregate += name.len();
                            if aggregate > 16 * 1024 * 1024 {
                                return None;
                            }
                            if out.names[kind].insert(name, index).is_some() {
                                out.writable = false;
                            }
                        } else {
                            out.writable = false;
                        }
                    }
                    depth += usize::from(!empty);
                },
                Event::End(_) => {
                    depth = depth.checked_sub(1)?;
                    if inside && depth == 1 {
                        out.insertion = start..start;
                        return Some(out);
                    }
                },
                Event::Eof => return None,
                _ => {},
            }
        }
    }

    /// One-based preset index or absent for an unknown or custom definition.
    pub fn preset(&self, key: Attr, name: &str) -> Option<usize> {
        Some(
            self.names[usize::from(key != Attr::StrokeDash)]
                .get(name)
                .copied()??
                + 1,
        )
    }

    /// The resource name for an edit, unless a conflicting definition exists.
    pub fn name(&self, key: Attr, preset: usize) -> Option<&'static str> {
        let i = preset.checked_sub(1)?;
        let name = if key == Attr::StrokeDash {
            DASHES.get(i)?.0
        } else {
            MARKERS.get(i)?.0
        };
        let entry = self.names[usize::from(key != Attr::StrokeDash)].get(name);
        (self.writable && entry.is_none_or(|v| *v == Some(i))).then_some(name)
    }
}

/// Presets referenced by one batch of graphic style edits.
#[derive(Default)]
pub struct Required(u16);

impl Required {
    /// Remember the built-in presets referenced by these attributes.
    pub fn include(&mut self, properties: &[(Attr, String)]) {
        for (attr, name) in properties {
            let index = match attr {
                Attr::StrokeDash => DASHES.iter().position(|d| d.0 == name),
                Attr::MarkerStart | Attr::MarkerEnd => MARKERS
                    .iter()
                    .position(|m| m.0 == name)
                    .map(|i| i + DASHES.len()),
                _ => None,
            };
            if let Some(i) = index {
                self.0 |= 1 << i;
            }
        }
    }

    /// Add only missing definitions, preserving all other package bytes.
    ///
    /// # Errors
    /// Returns an error for a missing styles container or invalid XML splice.
    pub fn publish(self, bytes: Vec<u8>) -> Result<Vec<u8>> {
        if self.0 == 0 {
            return Ok(bytes);
        }
        let source = OwnedPackage::from_bytes(bytes)?;
        let part = XmlSourcePart::load(&source, "styles.xml")?;
        let refused = || Error::Unsupported("cannot insert an ODF line resource".into());
        let xml = std::str::from_utf8(part.bytes()).map_err(|_| refused())?;
        let index = Outline::read(xml).ok_or_else(refused)?;
        let mut added = String::new();
        let mut remaining = self.0;
        while remaining != 0 {
            let i = remaining.trailing_zeros() as usize;
            remaining &= remaining - 1;
            let marker = i >= DASHES.len();
            let (key, id) = if marker {
                (Attr::MarkerStart, i - DASHES.len() + 1)
            } else {
                (Attr::StrokeDash, i + 1)
            };
            let name = index.name(key, id).ok_or_else(refused)?;
            if index.preset(key, name).is_some() {
                continue;
            }
            if marker {
                let (_, size, path) = MARKERS[id - 1];
                let m = marker::Definition {
                    name: name.into(),
                    display_name: None,
                    view_box: marker::ViewBox::new(0, 0, size, size),
                    path_data: marker::PathData::new(path)?,
                };
                marker::write_marker(&mut added, &m, index.standalone);
            } else {
                let (_, len, gap, n) = DASHES[i];
                let percent = |v| dash::Measure::new(f64::from(v), dash::MeasureUnit::Percent);
                let d = dash::Definition {
                    name: name.into(),
                    display_name: None,
                    style: Some(dash::Style::Rect),
                    dots1: Some(1),
                    dots1_length: Some(percent(len)?),
                    dots2: (n != 0).then_some(n),
                    dots2_length: (n != 0).then_some(percent(100)?),
                    distance: Some(percent(gap)?),
                };
                dash::write_dash(&mut added, &d, index.standalone);
            }
        }
        if added.is_empty() {
            let bytes = source.shared_bytes();
            drop(part);
            drop(source);
            return Ok(std::sync::Arc::unwrap_or_clone(bytes));
        }
        let range = index.insertion;
        let raw = &xml[range.clone()];
        if !raw.is_empty() {
            let name = crate::drawing::style::StartTag::parse(raw)?.name;
            added = format!("{}>{added}</{name}>", &raw[..raw.len() - 2]);
        }
        let proof = part.checked_range(range, raw.as_bytes())?;
        let expand = !raw.is_empty();
        let mut publication = XmlSplicePublication::new(part);
        if expand {
            publication.expand_empty(proof, added.into_bytes())?;
        } else {
            publication.replace(proof, AuthoredXmlFragment::markup(added.into_bytes())?)?;
        }
        crate::package::edit::replace_styles_xml_spliced(&source, publication)
    }
}
