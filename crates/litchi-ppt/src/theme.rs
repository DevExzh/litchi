//! The `PowerPoint` 2007 theme a legacy presentation carries.
//!
//! `PowerPoint` 2007 and later write each main master's DrawingML theme as an
//! embedded OPC package in a `RoundTripThemeAtom` ([MS-PPT] 2.11.27): the same
//! `a:theme` part a PPTX file holds. This module reads its color scheme and
//! font scheme; the package bytes stay exactly as stored.

mod embedded;
pub(crate) use embedded::Part;

use crate::slide_round_trip::ThemeKind;
use litchi_ole_common::xml_attributes::BytesStartExt as _;
use litchi_opc::OpcPackage;
use quick_xml::events::{BytesStart, Event};

use crate::ColorIndexKind;
use crate::package::{Error, Result};

/// The twelve DrawingML color-scheme slots, in `a:clrScheme` order.
pub const COLOR_SLOTS: [&str; 12] = [
    "dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
    "hlink", "folHlink",
];

/// The eight-color slide scheme ([MS-PPT] 2.5.14) projected into the
/// DrawingML roles in [`COLOR_SLOTS`] order. The fill supplies the first
/// theme accent. The last two accents repeat the first two.
pub static SLIDE_SCHEME_SLOTS: [ColorIndexKind; COLOR_SLOTS.len()] = [
    ColorIndexKind::Text,
    ColorIndexKind::Background,
    ColorIndexKind::TitleText,
    ColorIndexKind::Shadow,
    ColorIndexKind::Fill,
    ColorIndexKind::Accent1,
    ColorIndexKind::Accent2,
    ColorIndexKind::Accent3,
    ColorIndexKind::Fill,
    ColorIndexKind::Accent1,
    ColorIndexKind::Accent2,
    ColorIndexKind::Accent3,
];

/// A theme's typefaces for one script family.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct Fonts {
    pub latin: Option<String>,
    pub east_asian: Option<String>,
    pub complex: Option<String>,
}

/// A presentation theme: its color scheme and major and minor fonts.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct Theme {
    /// The color scheme's name (`a:clrScheme/@name`).
    pub name: Option<String>,
    /// Each slot of [`COLOR_SLOTS`] as `RRGGBB`; a system color reads as its
    /// last computed color.
    pub colors: [Option<[u8; 3]>; 12],
    /// The heading fonts (`a:majorFont`).
    pub major: Fonts,
    /// The body fonts (`a:minorFont`).
    pub minor: Fonts,
}

impl Theme {
    /// A slide override can replace colors or typefaces. An omitted
    /// value inherits, and an override never names the master scheme.
    pub(crate) fn retain_common(&mut self, next: Self, partial: bool) {
        for (a, b) in self.colors.iter_mut().zip(next.colors) {
            if (!partial || b.is_some()) && *a != b {
                *a = None;
            }
        }
        for (a, b) in [
            (&mut self.name, if partial { None } else { next.name }),
            (&mut self.major.latin, next.major.latin),
            (&mut self.major.east_asian, next.major.east_asian),
            (&mut self.major.complex, next.major.complex),
            (&mut self.minor.latin, next.minor.latin),
            (&mut self.minor.east_asian, next.minor.east_asian),
            (&mut self.minor.complex, next.minor.complex),
        ] {
            if (!partial || b.is_some()) && *a != b {
                *a = None;
            }
        }
    }

    /// The color of one slot of [`COLOR_SLOTS`].
    #[must_use]
    pub fn color(&self, slot: &str) -> Option<[u8; 3]> {
        COLOR_SLOTS
            .iter()
            .position(|name| *name == slot)
            .and_then(|index| self.colors[index])
    }
}

fn attribute(
    element: &BytesStart<'_>,
    decoder: quick_xml::encoding::Decoder,
    name: &[u8],
) -> Result<Option<String>> {
    for attribute in element.checked_attributes() {
        let attribute =
            attribute.map_err(|error| Error::Corrupted(format!("theme XML attribute: {error}")))?;
        if attribute.key.as_ref() == name {
            let value = attribute
                .decoded_and_normalized_value(quick_xml::XmlVersion::Explicit1_0, decoder)
                .map_err(|error| Error::Corrupted(format!("theme XML attribute: {error}")))?;
            return Ok(Some(value.into_owned()));
        }
    }
    Ok(None)
}

fn rgb(value: &str) -> Option<[u8; 3]> {
    if value.len() != 6 {
        return None;
    }
    let byte = |index: usize| u8::from_str_radix(value.get(index..index + 2)?, 16).ok();
    Some([byte(0)?, byte(2)?, byte(4)?])
}

/// Parse a DrawingML `a:theme` or `a:themeOverride` part.
///
/// # Errors
///
/// Returns [`Error::Corrupted`] for malformed XML.
pub fn parse(xml: &[u8]) -> Result<Theme> {
    read_part(xml).map(|(_, theme)| theme)
}

// Track only the direct paths that carry theme properties. In particular,
// extraClrSchemeLst offers alternate palettes, not the active scheme.
#[derive(Clone, Copy)]
enum Parent {
    Theme,
    Elements,
    Colors,
    Color(usize),
    Fonts,
    Major,
    Minor,
    Other,
}

fn read_part(xml: &[u8]) -> Result<(ThemeKind, Theme)> {
    use quick_xml::name::{Namespace, ResolveResult};

    let mut reader = quick_xml::NsReader::from_reader(xml);
    let mut theme = Theme::default();
    let mut kind = None;
    let mut parents = [Parent::Other; 4];
    let mut depth = 0usize;
    loop {
        let decoder = reader.decoder();
        let (ns, event) = reader
            .read_resolved_event()
            .map_err(|error| Error::Corrupted(format!("theme XML: {error}")))?;
        let element = match &event {
            Event::Start(element) | Event::Empty(element) => element,
            Event::End(_) => {
                depth -= 1;
                continue;
            },
            Event::Eof => break,
            _ => continue,
        };
        let local = element.local_name();
        let name = local.as_ref();
        let drawing = matches!(
            ns,
            ResolveResult::Bound(Namespace(
                b"http://schemas.openxmlformats.org/drawingml/2006/main"
            ))
        );
        let state = if depth == 0 {
            if kind.is_some() || !drawing {
                return Err(Error::Corrupted("invalid DrawingML theme root".into()));
            }
            match name {
                b"theme" => {
                    kind = Some(ThemeKind::Theme);
                    Parent::Theme
                },
                b"themeOverride" => {
                    kind = Some(ThemeKind::ThemeOverride);
                    Parent::Elements
                },
                _ => return Err(Error::Corrupted("invalid DrawingML theme root".into())),
            }
        } else if drawing && depth <= parents.len() {
            match (parents[depth - 1], name) {
                (Parent::Theme, b"themeElements") => Parent::Elements,
                (Parent::Elements, b"clrScheme") => {
                    theme.name = attribute(element, decoder, b"name")?;
                    Parent::Colors
                },
                (Parent::Colors, slot) => COLOR_SLOTS
                    .iter()
                    .position(|s| s.as_bytes() == slot)
                    .map_or(Parent::Other, Parent::Color),
                (Parent::Color(slot), b"srgbClr" | b"sysClr") => {
                    let key: &[u8] = if name == b"srgbClr" {
                        b"val"
                    } else {
                        b"lastClr"
                    };
                    theme.colors[slot] = attribute(element, decoder, key)?.as_deref().and_then(rgb);
                    Parent::Other
                },
                (Parent::Elements, b"fontScheme") => Parent::Fonts,
                (Parent::Fonts, b"majorFont") => Parent::Major,
                (Parent::Fonts, b"minorFont") => Parent::Minor,
                (role @ (Parent::Major | Parent::Minor), b"latin" | b"ea" | b"cs") => {
                    let fonts = if matches!(role, Parent::Major) {
                        &mut theme.major
                    } else {
                        &mut theme.minor
                    };
                    let face =
                        attribute(element, decoder, b"typeface")?.filter(|face| !face.is_empty());
                    match name {
                        b"latin" => fonts.latin = face,
                        b"ea" => fonts.east_asian = face,
                        _ => fonts.complex = face,
                    }
                    Parent::Other
                },
                _ => Parent::Other,
            }
        } else {
            Parent::Other
        };
        if matches!(event, Event::Start(_)) {
            if let Some(parent) = parents.get_mut(depth) {
                *parent = state;
            }
            depth += 1;
        }
    }
    match kind {
        Some(kind) if depth == 0 => Ok((kind, theme)),
        _ => Err(Error::Corrupted("incomplete DrawingML theme".into())),
    }
}

/// Read the theme of a `RoundTripThemeAtom` package.
///
/// # Errors
///
/// Returns [`Error::Corrupted`] when the package or its theme part is
/// malformed.
pub fn from_package(package: &crate::slide_round_trip::ThemePackage) -> Result<Theme> {
    let opc = OpcPackage::from_bytes(&package.data, litchi_opc::SourceLimits::default())
        .map_err(|error| Error::Corrupted(format!("theme package: {error}")))?;
    for part in opc.try_iter_parts() {
        let part =
            part.map_err(|error| Error::Corrupted(format!("theme package part: {error}")))?;
        if part.partname().to_string() == package.theme_part_name {
            return parse(part.blob());
        }
    }
    Err(Error::Corrupted("theme package has no theme part".into()))
}

#[cfg(test)]
mod tests {
    use super::{ThemeKind, parse, read_part};

    #[test]
    fn an_override_only_compares_the_roles_it_defines() {
        let mut master = parse(br#"<theme xmlns="http://schemas.openxmlformats.org/drawingml/2006/main">
            <themeElements>
              <clrScheme name="Design"><lt1><srgbClr val="FFFFFF"/></lt1><folHlink><srgbClr val="666666"/></folHlink></clrScheme>
              <fontScheme><majorFont><latin typeface="Heading"/></majorFont><minorFont><latin typeface="Body"/></minorFont></fontScheme>
            </themeElements></theme>"#).unwrap();
        let (kind, overlay) = read_part(br#"<themeOverride xmlns="http://schemas.openxmlformats.org/drawingml/2006/main">
            <clrScheme name=""><lt1><srgbClr val="FFFFFF"/></lt1><folHlink><srgbClr val="333333"/></folHlink></clrScheme>
        </themeOverride>"#).unwrap();
        master.retain_common(overlay, kind == ThemeKind::ThemeOverride);
        assert_eq!(master.name.as_deref(), Some("Design"));
        assert_eq!(master.major.latin.as_deref(), Some("Heading"));
        assert_eq!(master.minor.latin.as_deref(), Some("Body"));
        assert_eq!(master.color("lt1"), Some([255; 3]));
        assert_eq!(master.color("folHlink"), None);
    }
}
