//! Impress stroke presets. Match the definition, since the resource name
//! can be localized or refer to a different pattern in another document.

use super::area;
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

mod pattern;
pub use pattern::Pattern;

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

// Name, extent of the square view box and path.
static MARKERS: &[(&str, &str, &str)] = &[
    ("LitchiTriangle", "300", "M150 0l150 300h-300z"),
    ("LitchiStealth", "300", "M150 0l150 300-150-120-150 120z"),
    ("LitchiDiamond", "300", "M150 0l150 150-150 150-150-150z"),
    (
        "LitchiOval",
        "300",
        "M150 0l75 21 54 54 21 75-21 75-54 54-75 21-75-21-54-54-21-75 21-75 54-54z",
    ),
    (
        "LitchiArrow",
        "350",
        "M175 0l175 274-76 76-49-75v75h-101v-75l-49 75-75-76z",
    ),
];

// Project only the fields that identify a preset. Ignore producer extensions
// and local namespace bindings without rejecting the other definitions.
fn identify(
    reader: &ResolvedReader<'_>,
    tag: &BytesStart<'_>,
    marker: bool,
) -> Option<(String, Option<usize>, Option<Pattern>)> {
    let mut name = None;
    let mut rect = true;
    // Presets compare the two counts and percentage lengths exactly.
    // Custom patterns also support inches and a small rounding tolerance.
    let mut numbers = [None; 5];
    let mut pattern = [None; 5];
    let mut inches = None;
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
        if ns.as_ref() == DRAWNS.as_bytes() {
            let i = match local.as_ref() {
                b"name" if value.len() <= 65536 => {
                    name = Some(value.into_owned());
                    continue;
                },
                b"style" => {
                    rect = value == "rect";
                    continue;
                },
                b"dots1" => 0,
                b"dots2" => 1,
                b"dots1-length" => 2,
                b"dots2-length" => 3,
                b"distance" => 4,
                _ => continue,
            };
            let raw = if i < 2 {
                Some(&*value)
            } else {
                value.strip_suffix('%')
            };
            numbers[i] = raw.and_then(|s| s.parse::<f64>().ok());
            pattern[i] = if i < 2 {
                numbers[i].and_then(|n| (n == f64::from(n as u32)).then_some(n as u32))
            } else if *inches.get_or_insert_with(|| value.ends_with("in")) {
                Pattern::measure(&value, true)
            } else {
                numbers[i].and_then(|n| Pattern::scaled(n, false))
            };
        } else if ns.as_ref() == SVGNS.as_bytes() {
            match local.as_ref() {
                b"viewBox" => view = Some(value.into_owned()),
                b"d" if value.len() < 128 => path = Some(value.into_owned()),
                _ => {},
            }
        }
    }
    let mut custom = None;
    let index = if marker {
        let boxed = |w, h| {
            let view = view.as_deref().unwrap_or_default();
            view.split_ascii_whitespace().eq(["0", "0", w, h])
        };
        if boxed("20", "30")
            && matches!(
                path.as_deref(),
                Some("M10 0l-10 30h20z" | "m10 0-10 30h20z")
            )
        {
            Some(0)
        } else {
            MARKERS
                .iter()
                .position(|&(_, size, d)| boxed(size, size) && path.as_deref() == Some(d))
        }
    } else {
        let preset = DASHES.iter().position(|&(_, len, gap, n)| {
            let [dots1, dots2, len1, len2, distance] = numbers;
            rect && dots1 == Some(1.)
                && dots2.unwrap_or(0.) == f64::from(n)
                && len1 == Some(f64::from(len))
                && distance == Some(f64::from(gap))
                && (n == 0 || len2 == Some(100.))
        });
        if rect
            && (preset.is_none()
                || name
                    .as_deref()
                    .is_some_and(|n| n.starts_with("LitchiPattern_")))
        {
            custom = Pattern::from_odf(pattern, inches.unwrap_or_default());
        }
        preset
    };
    Some((name?, index, custom))
}

/// Named line resources and the insertion point in an ODF styles part.
#[derive(Debug, Default)]
pub struct Outline {
    pub fills: area::Index,
    names: [HashMap<String, Option<usize>>; 2],
    patterns: HashMap<String, Pattern>,
    insertion: Range<usize>,
    writable: bool,
    standalone: bool,
}

enum FillSource<'a> {
    Generator(&'a str),
    Known(area::Angles),
}

impl Outline {
    /// Index only the direct children of the common styles container.
    /// Malformed definitions do not hide other readable presets.
    pub fn read(xml: &str) -> Option<Self> {
        Self::scan(xml, None)
    }

    /// Include the names and placements of area fills.
    pub fn with_fills(xml: &str, generator: &str) -> Option<Self> {
        Self::scan(xml, Some(FillSource::Generator(generator)))
    }

    fn scan(xml: &str, source: Option<FillSource<'_>>) -> Option<Self> {
        let mut reader =
            ResolvedReader::from_xml(xml, XmlStreamLimits::owner_default_value()).ok()?;
        let offsets = XmlOffsets::new(xml);
        let mut out = Self {
            writable: true,
            ..Self::default()
        };
        let fills = source.is_some();
        let mut aggregate = 0usize;
        let mut depth = 0usize;
        let mut inside = false;
        loop {
            let start = offsets.position(reader.buffer_position()).ok()?;
            let (ns, event) = reader.read_resolved_event().ok()?;
            let empty = matches!(event, Event::Empty(_));
            match event {
                Event::Start(tag) | Event::Empty(tag) => {
                    if depth == 0
                        && let Some(source) = &source
                    {
                        out.fills.angles = match source {
                            FillSource::Generator(g) => {
                                area::Angles::for_document(&reader, &tag, g)
                            },
                            FillSource::Known(angles) => *angles,
                        };
                    } else if fills && inside && depth == 3 {
                        let stop = tag.local_name().as_ref() == b"gradient-stop"
                            && matches!(ns,ResolveResult::Bound(n) if n.as_ref()==crate::namespace::LOEXTNS.as_bytes());
                        out.fills.child(&reader, &tag, stop);
                    } else if depth == 1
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
                        && matches!(ns, ResolveResult::Bound(n) if n.as_ref() == DRAWNS.as_bytes()
                            || fills && n.as_ref() == SVGNS.as_bytes()
                                && matches!(tag.local_name().as_ref(), b"linearGradient" | b"radialGradient"))
                    {
                        let kind = match tag.local_name().as_ref() {
                            b"stroke-dash" => 0,
                            b"marker" => 1,
                            _ => {
                                if fills {
                                    let end = if empty {
                                        offsets.position(reader.buffer_position()).ok()?
                                    } else {
                                        start
                                    };
                                    out.fills
                                        .record(&reader, &tag, start..end, &mut aggregate)?;
                                }
                                depth += usize::from(!empty);
                                continue;
                            },
                        };
                        if out.names[kind].len() >= 65536 {
                            return None;
                        }
                        if let Some((name, index, pattern)) = identify(&reader, &tag, kind == 1) {
                            aggregate += name.len();
                            if aggregate > 16 * 1024 * 1024 {
                                return None;
                            }
                            if let Some(pattern) = pattern {
                                out.patterns.insert(name.clone(), pattern);
                            } else if kind == 0 {
                                out.patterns.remove(&name);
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
                    if fills && inside && depth == 2 {
                        out.fills
                            .end(offsets.position(reader.buffer_position()).ok()?);
                    }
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
        let preset = self.matching_preset(key, name)?;
        (key != Attr::StrokeDash || !self.patterns.contains_key(name)).then_some(preset)
    }

    /// The preset matching the definition, even for an explicitly custom dash.
    #[doc(hidden)]
    pub fn matching_preset(&self, key: Attr, name: &str) -> Option<usize> {
        Some(
            self.names[usize::from(key != Attr::StrokeDash)]
                .get(name)
                .copied()??
                + 1,
        )
    }

    /// A non-preset dash with the original unit of measure.
    pub fn pattern(&self, name: &str) -> Option<Pattern> {
        self.patterns.get(name).copied()
    }

    /// Reserve a stable name without replacing a producer's resource.
    pub fn pattern_name(&self, pattern: Pattern) -> Option<String> {
        let name = pattern.name();
        (self.writable
            && (!self.names[0].contains_key(&name) || self.pattern(&name) == Some(pattern)))
        .then_some(name)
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
pub struct Required {
    presets: u16,
    patterns: Vec<Pattern>,
    additions: Vec<area::Fill>,
    flat: bool,
    angles: area::Angles,
    retired: [std::collections::HashSet<String>; 3],
}

impl Required {
    /// Publish a new fill and retire only names the edit replaced.
    pub fn area(
        &mut self,
        fill: Option<&area::Fill>,
        old: &[(Attr, String)],
        flat: bool,
        angles: area::Angles,
    ) {
        self.angles = angles;
        self.flat = flat;
        self.additions.extend(fill.cloned());
        for (attr, name) in old {
            if let Some(i) = area::REFERENCES.iter().position(|key| key == attr) {
                self.retired[i].insert(name.clone());
            }
        }
    }

    /// Remember the built-in presets referenced by these attributes.
    pub fn include(&mut self, properties: &[(Attr, String)]) {
        for (attr, name) in properties {
            let index = match attr {
                Attr::StrokeDash => {
                    if let Some(pattern) = Pattern::from_name(name) {
                        self.patterns.push(pattern);
                    }
                    DASHES.iter().position(|d| d.0 == name)
                },
                Attr::MarkerStart | Attr::MarkerEnd => MARKERS
                    .iter()
                    .position(|m| m.0 == name)
                    .map(|i| i + DASHES.len()),
                _ => None,
            };
            if let Some(i) = index {
                self.presets |= 1 << i;
            }
        }
    }

    /// Add only missing definitions, preserving all other package bytes.
    ///
    /// # Errors
    /// Returns an error for a missing styles container or invalid XML splice.
    pub fn publish(mut self, bytes: Vec<u8>) -> Result<Vec<u8>> {
        let retire = self.retired.iter().any(|s| !s.is_empty());
        let fills = retire || !self.additions.is_empty();
        if self.presets == 0 && self.patterns.is_empty() && !fills {
            return Ok(bytes);
        }
        let source = OwnedPackage::from_bytes(bytes)?;
        let part = XmlSourcePart::load(&source, "styles.xml")?;
        let refused = || Error::Unsupported("cannot insert an ODF line resource".into());
        let xml = std::str::from_utf8(part.bytes()).map_err(|_| refused())?;
        let index = Outline::scan(xml, fills.then_some(FillSource::Known(self.angles)))
            .ok_or_else(refused)?;
        let mut added = String::new();
        let mut remaining = self.presets;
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
            // The values need no escapes.
            if marker {
                let (_, size, path) = MARKERS[id - 1];
                added.push_str("<draw:marker");
                if index.standalone {
                    added.push_str(&format!(r#" xmlns:draw="{DRAWNS}" xmlns:svg="{SVGNS}""#));
                }
                added.push_str(&format!(
                    r#" draw:name="{name}" svg:viewBox="0 0 {size} {size}" svg:d="{path}"/>"#
                ));
            } else {
                let (_, len, gap, n) = DASHES[i];
                added.push_str("<draw:stroke-dash");
                if index.standalone {
                    added.push_str(&format!(r#" xmlns:draw="{DRAWNS}""#));
                }
                added.push_str(&format!(
                    r#" draw:name="{name}" draw:style="rect" draw:dots1="1" draw:dots1-length="{len}%""#
                ));
                if n != 0 {
                    added.push_str(&format!(r#" draw:dots2="{n}" draw:dots2-length="100%""#));
                }
                added.push_str(&format!(r#" draw:distance="{gap}%"/>"#));
            }
        }
        let mut written = std::collections::HashSet::new();
        for pattern in self.patterns {
            let name = index.pattern_name(pattern).ok_or_else(refused)?;
            if index.pattern(&name).is_none() && written.insert(name.clone()) {
                pattern.write(&name, &mut added);
            }
        }
        for fill in self.additions {
            let name = index.fills.name(&fill);
            if index.fills.get(fill.reference(), &name).is_none() && written.insert(name.clone()) {
                fill.write(&name, &mut added, self.angles);
            }
        }
        let mut publication = XmlSplicePublication::new(part.clone());
        let mut removed = false;
        if retire {
            let content = XmlSourcePart::load(&source, "content.xml")?;
            let text = std::str::from_utf8(content.bytes()).map_err(|_| refused())?;
            if area::retain_referenced(text, &mut self.retired, false).is_some()
                && area::retain_referenced(xml, &mut self.retired, self.flat).is_some()
            {
                for (key, names) in area::REFERENCES.into_iter().zip(self.retired) {
                    for name in names {
                        if let Some(range) = index.fills.entry(key, &name).map(|d| &d.range)
                            && !range.is_empty()
                        {
                            let proof =
                                part.checked_range(range.clone(), xml[range.clone()].as_bytes())?;
                            publication.replace(proof, AuthoredXmlFragment::deletion())?;
                            removed = true;
                        }
                    }
                }
            }
        }
        if added.is_empty() {
            if removed {
                return crate::package::edit::replace_styles_xml_spliced(&source, publication);
            }
            drop(publication);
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
        if expand {
            publication.expand_empty(proof, added.into_bytes())?;
        } else {
            publication.replace(proof, AuthoredXmlFragment::markup(added.into_bytes())?)?;
        }
        crate::package::edit::replace_styles_xml_spliced(&source, publication)
    }
}
