//! Named area fills in the common drawing style container.
use super::{gradient::LegacyStyle, hatch::Style, write_attribute};
use crate::{
    core::{ResolvedReader, XmlStreamLimits},
    drawing::GraphicAttribute as Attr,
    namespace::{DRAWNS, OFFICENS, XLINKNS},
    value::{Angle, RGBColor, parse_color, parse_length},
};
use quick_xml::{
    XmlVersion,
    events::{BytesStart, Event},
    name::ResolveResult,
};
use std::{
    collections::HashMap,
    hash::{DefaultHasher, Hash, Hasher},
    ops::Range,
};

pub static GEOMETRIES: &[LegacyStyle] = &[
    LegacyStyle::Linear,
    LegacyStyle::Axial,
    LegacyStyle::Radial,
    LegacyStyle::Ellipsoid,
    LegacyStyle::Square,
    LegacyStyle::Rectangular,
];

static HATCH_STYLES: &[Style] = &[Style::Single, Style::Double, Style::Triple];

pub const REFERENCES: [Attr; 3] = [
    Attr::FillGradientName,
    Attr::FillHatchName,
    Attr::FillImageName,
];

/// Interpretation and spelling of gradient angles without an explicit unit.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub enum Angles {
    #[default]
    Degrees,
    Tenths,
}

impl Angles {
    pub(super) fn for_document(
        reader: &ResolvedReader<'_>,
        root: &BytesStart<'_>,
        generator: &str,
    ) -> Self {
        if generator.contains("PowerPoint") {
            return Self::Tenths;
        }
        for a in root.attributes().with_checks(false).flatten() {
            let (ns, local) = reader.resolver().resolve_attribute(a.key);
            if local.as_ref() == b"version"
                && matches!(ns, ResolveResult::Bound(n) if n.as_ref() == OFFICENS.as_bytes())
            {
                let version = a
                    .decoded_and_normalized_value(XmlVersion::Explicit1_0, reader.decoder())
                    .ok();
                return match version.as_deref() {
                    Some(v) if v < "1.2" => Self::Tenths,
                    Some("1.2") if legacy_impress(generator.trim()) => Self::Tenths,
                    _ => Self::Degrees,
                };
            }
        }
        // Impress treats a missing office:version like a pre-1.2 document.
        Self::Tenths
    }
}

// Impress identifies old ODF 1.2 writers by the project and build suffix.
// A product name alone does not enable the compatibility behaviour.
fn legacy_impress(generator: &str) -> bool {
    let Some((product, project)) = generator.split_once(' ') else {
        return false;
    };
    let Some((name, build)) = project.trim_ascii_start().split_once('/') else {
        return false;
    };
    if name == "LibreOffice_project" {
        return product
            .split_once('/')
            .is_some_and(|(_, version)| matches!(version.as_bytes(), [b'3'..=b'6', b'.', ..]));
    }
    // OpenOffice and StarOffice share the update and build notation
    // (e.g. 416m1$Build-9790). Impress recognizes only the shipped 3.x
    // updates, with a build cutoff for the original 3.0 release.
    let Some((update, milestone)) = build.split_once('m') else {
        return false;
    };
    let Some((_, number)) = milestone.split_once("$Build-") else {
        return false;
    };
    match update.parse::<u32>() {
        Ok(300) => number
            .split(' ')
            .next()
            .and_then(|n| n.parse::<u32>().ok())
            .is_some_and(|n| n <= 9379),
        Ok(310 | 320 | 330 | 340 | 400..) => true,
        _ => false,
    }
}

/// Gradients use hundredths of a degree. Hatches use tenths of a degree and hundredths of a millimetre.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub enum Fill {
    Gradient {
        style: LegacyStyle,
        start: RGBColor,
        end: RGBColor,
        angle: u16,
        border: u8,
        center: [u8; 2],
    },
    Hatch {
        style: Style,
        color: RGBColor,
        angle: u16,
        spacing: u32,
    },
    Image(String),
}

impl Fill {
    pub fn reference(&self) -> Attr {
        match self {
            Self::Gradient { .. } => REFERENCES[0],
            Self::Hatch { .. } => REFERENCES[1],
            Self::Image(_) => REFERENCES[2],
        }
    }

    #[inline(never)]
    pub(super) fn write(&self, name: &str, out: &mut String, angles: Angles) {
        use std::fmt::Write as _;
        let tag = match self {
            Self::Gradient { .. } => "gradient",
            Self::Hatch { .. } => "hatch",
            Self::Image(_) => "fill-image",
        };
        let _ = write!(out, r#"<draw:{tag} xmlns:draw="{DRAWNS}""#);
        write_attribute(out, "draw:name", name);
        match self {
            Self::Gradient {
                style,
                start,
                end,
                angle,
                border,
                center: [x, y],
            } => {
                let _ = write!(
                    out,
                    r#" draw:style="{}" draw:start-color="{}" draw:end-color="{}" draw:start-intensity="100%" draw:end-intensity="100%" draw:border="{border}%""#,
                    style.as_str(),
                    start.to_hex_string(),
                    end.to_hex_string()
                );
                if *style != LegacyStyle::Radial {
                    // PowerPoint reads the numeric part in tenths of a
                    // degree even when the value has a degree suffix.
                    let (scale, unit) = match angles {
                        Angles::Degrees => (100., "deg"),
                        Angles::Tenths => (10., ""),
                    };
                    let _ = write!(out, r#" draw:angle="{}{unit}""#, f64::from(*angle) / scale);
                }
                if !matches!(style, LegacyStyle::Linear | LegacyStyle::Axial) {
                    let _ = write!(out, r#" draw:cx="{x}%" draw:cy="{y}%""#);
                }
            },
            Self::Hatch {
                style,
                color,
                angle,
                spacing,
            } => {
                let _ = write!(
                    out,
                    r#" draw:style="{}" draw:color="{}" draw:distance="{}mm" draw:rotation="{angle}""#,
                    style.as_str(),
                    color.to_hex_string(),
                    f64::from(*spacing) / 100.
                );
            },
            Self::Image(href) => {
                let _ = write!(
                    out,
                    r#" xmlns:xlink="{XLINKNS}" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad""#
                );
                write_attribute(out, "xlink:href", href);
            },
        }
        out.push_str("/>");
    }
}

#[derive(Debug, Default)]
pub struct Index {
    pub angles: Angles,
    items: [HashMap<String, usize>; 3],
    by_value: HashMap<String, usize>,
    definitions: Vec<Definition>,
    pending: Option<Pending>,
}

#[derive(Debug)]
pub(super) struct Definition {
    fill: Option<Fill>,
    pub(super) range: Range<usize>,
    name: String,
    stepped: bool,
}

#[derive(Debug)]
struct Pending {
    stepped: bool,
    name: String,
    kind: usize,
    start: usize,
    fill: Option<Fill>,
    stops: usize,
    extended: bool,
}

impl Index {
    pub fn get(&self, key: Attr, name: &str) -> Option<&Fill> {
        self.entry(key, name)?.fill.as_ref()
    }

    pub fn paint(&self, key: Attr, name: &str) -> Option<(&Fill, bool)> {
        let definition = self.entry(key, name)?;
        Some((definition.fill.as_ref()?, definition.stepped))
    }

    pub(super) fn entry(&self, key: Attr, name: &str) -> Option<&Definition> {
        let kind = REFERENCES.iter().position(|&a| a == key)?;
        self.definitions.get(*self.items[kind].get(name)?)
    }

    // A compact name is also the lookup key. Verify the whole definition
    // before reusing a result, including a producer's existing name.
    fn key(fill: &Fill) -> String {
        let mut hash = DefaultHasher::new();
        fill.hash(&mut hash);
        format!("LitchiFill{:016x}", hash.finish())
    }

    pub fn name(&self, fill: &Fill) -> String {
        let mut name = Self::key(fill);
        if let Some(&i) = self.by_value.get(&name) {
            let stored = &self.definitions[i];
            if stored.fill.as_ref() == Some(fill) {
                return stored.name.clone();
            }
        }
        // An editor may keep a generated name after changing its definition.
        // Resolve against the same immutable index at admission and publication.
        let base = name.len();
        let mut suffix = 0;
        while self.entry(fill.reference(), &name).is_some() {
            use std::fmt::Write as _;
            name.truncate(base);
            suffix += 1;
            let _ = write!(name, "_{suffix}");
        }
        name
    }

    // Match by resolved names. Producer extensions or a broken definition
    // elsewhere in the file must not disable every other fill.
    #[inline(never)]
    pub(super) fn record(
        &mut self,
        reader: &ResolvedReader<'_>,
        tag: &BytesStart<'_>,
        range: Range<usize>,
        aggregate: &mut usize,
    ) -> Option<()> {
        let kind = match tag.local_name().as_ref() {
            b"gradient" | b"linearGradient" | b"radialGradient" => 0,
            b"hatch" => 1,
            b"fill-image" => 2,
            _ => return Some(()),
        };
        if self.items[kind].len() >= 65536 {
            return None;
        }
        let mut fields: [Option<String>; 14] = Default::default();
        static FIELDS: &[&[u8]] = &[
            b"name",
            b"style",
            b"start-color",
            b"end-color",
            b"angle",
            b"border",
            b"cx",
            b"cy",
            b"color",
            b"rotation",
            b"distance",
            b"start-intensity",
            b"end-intensity",
        ];
        let mut stepped = false;
        for attr in tag.attributes().flatten() {
            let (ResolveResult::Bound(ns), local) = reader.resolver().resolve_attribute(attr.key)
            else {
                continue;
            };
            let i = if ns.as_ref() == XLINKNS.as_bytes() && local.as_ref() == b"href" {
                13
            } else if ns.as_ref() == DRAWNS.as_bytes() {
                if local.as_ref() == b"step-count" {
                    stepped = attr.value.as_ref() != b"0";
                    continue;
                }
                let Some(i) = FIELDS.iter().position(|&s| s == local.as_ref()) else {
                    continue;
                };
                i
            } else {
                continue;
            };
            let s = attr
                .decoded_and_normalized_value(XmlVersion::Explicit1_0, reader.decoder())
                .ok()?;
            *aggregate += s.len();
            if *aggregate > 16 * 1024 * 1024 {
                return None;
            }
            if s.len() <= 65536 {
                fields[i] = Some(s.into_owned());
            }
        }
        if let Some(name) = fields[0].take() {
            self.pending = Some(Pending {
                stepped,
                name,
                kind,
                start: range.start,
                fill: decode(kind, &fields, self.angles),
                stops: 0,
                extended: false,
            });
            if !range.is_empty() {
                self.end(range.end);
            }
        }
        Some(())
    }

    // Impress also writes its explicit color stops. Reusing only the two
    // fallback colors of a multistop gradient would change its appearance.
    pub(super) fn child(&mut self, reader: &ResolvedReader<'_>, tag: &BytesStart<'_>, stop: bool) {
        let Some(p) = &mut self.pending else { return };
        if !stop {
            p.extended = true;
            return;
        }
        let Some(Fill::Gradient { start, end, .. }) = &p.fill else {
            return;
        };
        let expected = [*start, *end].get(p.stops).copied();
        let mut color = None;
        let mut offset = None;
        for a in tag.attributes().flatten() {
            let (ResolveResult::Bound(ns), local) = reader.resolver().resolve_attribute(a.key)
            else {
                continue;
            };
            let Ok(text) = std::str::from_utf8(&a.value) else {
                continue;
            };
            if ns.as_ref() == crate::namespace::LOEXTNS.as_bytes()
                && local.as_ref() == b"color-value"
            {
                color = parse_color(text).ok();
            } else if ns.as_ref() == crate::namespace::SVGNS.as_bytes()
                && local.as_ref() == b"offset"
            {
                offset = text.parse::<f64>().ok();
            }
        }
        if expected.is_none() || color != expected || offset != Some(p.stops as f64) {
            p.fill = None;
        }
        p.stops += 1;
    }

    pub(super) fn end(&mut self, end: usize) {
        let Some(mut p) = self.pending.take() else {
            return;
        };
        if p.stops == 1 {
            p.fill = None;
        }
        let id = self.definitions.len();
        if let Some(existing) = self.items[p.kind].get(&p.name) {
            let entry = &mut self.definitions[*existing];
            entry.fill = None;
            entry.range = 0..0;
            return;
        }
        if !p.stepped
            && let Some(f) = &p.fill
        {
            self.by_value.entry(Self::key(f)).or_insert(id);
        }
        let range = if p.extended || p.fill.is_none() {
            0..0
        } else {
            p.start..end
        };
        self.items[p.kind].insert(p.name.clone(), id);
        self.definitions.push(Definition {
            fill: p.fill,
            range,
            name: p.name,
            stepped: p.stepped,
        });
    }
}

#[inline(never)]
fn decode(kind: usize, fields: &[Option<String>], angles: Angles) -> Option<Fill> {
    let get = |i: usize| fields[i].as_deref();
    let angle = |i| {
        let a: Angle = get(i).unwrap_or("0").parse().ok()?;
        // Hatch rotation is always in tenths when unitless.
        let n = if a.unit().is_some() || (i == 4 && angles == Angles::Degrees) {
            a.degrees() * 10.
        } else {
            a.value()
        };
        let scale = if i == 4 { 10. } else { 1. };
        let value = n * scale;
        ((value.round() - value).abs() < 1e-7)
            .then(|| value.round().rem_euclid(3600. * scale) as u16)
    };
    let percent = |i, default| {
        let Some(s) = get(i) else {
            return Some(default);
        };
        let n: f64 = s.strip_suffix('%')?.parse().ok()?;
        (n.fract() == 0. && (0.0..=100.).contains(&n)).then_some(n as u8)
    };
    let color = |i, j| {
        let rgb = parse_color(get(i)?).ok()?;
        let scale = u16::from(percent(j, 100)?);
        let channel = |v| (u16::from(v) * scale / 100) as u8;
        Some(RGBColor::new(
            channel(rgb.r),
            channel(rgb.g),
            channel(rgb.b),
        ))
    };
    Some(match kind {
        0 => {
            let name = get(1)?;
            let style = GEOMETRIES.iter().copied().find(|g| g.as_str() == name)?;
            Fill::Gradient {
                style,
                start: color(2, 11)?,
                end: color(3, 12)?,
                angle: if style == LegacyStyle::Radial {
                    0
                } else {
                    angle(4)?
                },
                border: percent(5, 0)?,
                center: if matches!(style, LegacyStyle::Linear | LegacyStyle::Axial) {
                    [50, 50]
                } else {
                    [percent(6, 50)?, percent(7, 50)?]
                },
            }
        },
        1 => Fill::Hatch {
            style: {
                let name = get(1)?;
                HATCH_STYLES.iter().copied().find(|g| g.as_str() == name)?
            },
            color: parse_color(get(8)?).ok()?,
            angle: angle(9)?,
            spacing: (parse_length(get(10)?).ok()?.to_centimeters().ok()?.value() * 1000.).round()
                as u32,
        },
        _ => Fill::Image(get(13)?.to_owned()),
    })
}

/// Forget a candidate for deletion if any part still refers to it.
pub(super) fn retain_referenced(
    xml: &str,
    candidates: &mut [std::collections::HashSet<String>; 3],
    skip_automatic: bool,
) -> Option<()> {
    let mut reader = ResolvedReader::from_xml(xml, XmlStreamLimits::owner_default_value()).ok()?;
    loop {
        match reader.read_resolved_event().ok()?.1 {
            // Flat packages project the same automatic styles into both
            // parts. Only the edited content.xml copy will be merged back.
            Event::Start(tag)
                if skip_automatic && tag.local_name().as_ref() == b"automatic-styles" =>
            {
                let mut depth = 1;
                while depth > 0 {
                    match reader.read_event().ok()? {
                        Event::Start(_) => depth += 1,
                        Event::End(_) => depth -= 1,
                        Event::Eof => return None,
                        _ => {},
                    }
                }
            },
            Event::Start(tag) | Event::Empty(tag) => {
                for attr in tag.attributes() {
                    let attr = attr.ok()?;
                    let i = match attr.key.local_name().as_ref() {
                        b"fill-gradient-name" => 0,
                        b"fill-hatch-name" => 1,
                        b"fill-image-name" => 2,
                        _ => continue,
                    };
                    let value = attr
                        .decoded_and_normalized_value(XmlVersion::Explicit1_0, reader.decoder())
                        .ok()?;
                    candidates[i].remove(value.as_ref());
                }
            },
            Event::Eof => return Some(()),
            _ => {},
        }
    }
}
