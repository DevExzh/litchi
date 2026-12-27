//! Impress stores area paint a second time in the paragraph style
//! referenced by draw:text-style-name. Individual fields there override
//! the drawing style. The outline and text insets remain drawing properties.

use super::{AutomaticStyles, Object, property_value};
use crate::scene::{Prefixes, Scene};
use litchi_odf_common::drawing::GraphicAttribute as Attr;

pub(crate) fn area(key: Attr) -> bool {
    matches!(
        key,
        Attr::Fill
            | Attr::FillColor
            | Attr::Opacity
            | Attr::FillGradientName
            | Attr::FillHatchName
            | Attr::FillImageName
            | Attr::FillHatchSolid
            | Attr::FillImageWidth
            | Attr::FillImageHeight
            | Attr::FillImageRefPoint
            | Attr::Repeat
    )
}

pub(crate) fn equal(key: Attr, old: &str, new: &str) -> bool {
    if key == Attr::FillColor {
        return old.eq_ignore_ascii_case(new);
    }
    if key == Attr::Opacity {
        let percent = |s: &str| s.strip_suffix('%')?.parse::<f64>().ok();
        if let Some(value) = percent(old) {
            return Some(value) == percent(new);
        }
    }
    old == new
}

/// A graphic properties element borrowed from an automatic style.
#[derive(Debug)]
pub struct GraphicProperties<'a> {
    prefixes: &'a Prefixes,
    tag: &'a str,
    paint: Option<&'a str>,
}

impl<'a> GraphicProperties<'a> {
    /// Whether a dump that reproduced the area paint covered this whole style.
    #[doc(hidden)]
    pub fn only_paint(&self, xml: &str, base: &crate::scene::AutomaticStyle) -> bool {
        if base.parent().is_some() || self.tag.is_empty() || self.paint.is_some() {
            return false;
        }
        let Some(inner) = xml.get(base.start_tag.end..base.range.end) else {
            return false;
        };
        let Some(tail) = inner.trim_start().strip_prefix(self.tag) else {
            return false;
        };
        tail.trim_start().starts_with("</")
            && self.tag.ends_with("/>")
            && super::raw_attributes(self.tag.as_bytes()).all(|(name, _)| {
                matches!(
                    super::local(name),
                    b"fill"
                        | b"fill-color"
                        | b"fill-gradient-name"
                        | b"fill-hatch-name"
                        | b"fill-hatch-solid"
                        | b"opacity"
                )
            })
    }

    /// Direct graphic tag shared by all objects with this outline.
    /// The paragraph's area paint cannot override strokes.
    #[doc(hidden)]
    pub fn outline_source(&self) -> &str {
        self.tag
    }

    /// Raw clipping rectangle, borrowed unless XML entities need expansion.
    #[must_use]
    pub fn clip(&self) -> Option<std::borrow::Cow<'a, str>> {
        let (prefix, local) = self.prefixes.graphic_name(Attr::Clip)?;
        property_value(self.tag, prefix, local)
    }

    /// The local value, without applying defaults from the master.
    #[must_use]
    pub fn get(&self, key: Attr) -> Option<String> {
        let (prefix, local) = self.prefixes.graphic_name(key)?;
        if area(key)
            && let Some(value) = self
                .paint
                .and_then(|tag| property_value(tag, prefix, local))
        {
            return Some(value.into_owned());
        }
        // A shape query asks for every field, most of them absent.
        // Avoid walking the entire attribute list for missing names.
        if !self.tag.contains(local) {
            return None;
        }
        super::property(self.tag, prefix, local)
    }

    pub(crate) fn matches(&self, key: Attr, value: &str) -> bool {
        let Some((prefix, local)) = self.prefixes.graphic_name(key) else {
            return false;
        };
        if key == Attr::Opacity && property_value(self.tag, prefix, "opacity-name").is_some() {
            return false;
        }
        let explicit = property_value(self.tag, prefix, local).or_else(|| {
            area(key)
                .then_some(self.paint)
                .flatten()
                .and_then(|tag| property_value(tag, prefix, local))
        });
        match explicit {
            Some(current) => equal(key, &current, value),
            None if key == Attr::FillHatchSolid => value == "false",
            None => key == Attr::Fill && value == "solid" && self.get(Attr::FillColor).is_some(),
        }
    }
}

impl Scene {
    /// Whether the content root binds the style and XSL-FO names for picture cropping.
    #[must_use]
    pub fn can_write_clip(&self) -> bool {
        self.prefixes.style.is_some() && self.prefixes.fo.is_some()
    }

    /// Whether an outline can use the document's drawing and property prefixes.
    /// A solid stroke or dash can be stored without an SVG namespace.
    #[must_use]
    pub fn can_write_outline(
        &self,
        xml: &str,
        object: Option<&Object>,
        changes: &[(Attr, String)],
    ) -> bool {
        self.prefixes.style.is_some()
            && self.prefixes.draw.is_some()
            && object.is_none_or(|o| self.graphic_family(xml, o).is_some())
            && changes
                .iter()
                .all(|(key, _)| self.prefixes.graphic_name(*key).is_some())
    }

    /// Whether the paragraph copy of the requested area paint can be updated.
    /// Alternate bindings elsewhere on a paragraph style matter only when
    /// the style would actually need to be copied.
    #[must_use]
    pub fn can_sync_paint(
        &self,
        xml: &str,
        styles: &AutomaticStyles,
        object: &Object,
        changes: &[(Attr, String)],
    ) -> bool {
        let Some(style) = object
            .text_style_name()
            .and_then(|n| styles.get("paragraph", n))
            .filter(|s| styles.tags.check(s.range.start, s.range.end).is_err())
        else {
            return true;
        };
        let Some(tag) = self.paint_tag(xml, style, &styles.tags) else {
            return true;
        };
        changes.iter().all(|(key, value)| {
            !area(*key)
                || self
                    .prefixes
                    .graphic_name(*key)
                    .is_none_or(|(draw, local)| {
                        (*key != Attr::Opacity
                            || property_value(tag, draw, "opacity-name").is_none())
                            && property_value(tag, draw, local)
                                .is_none_or(|old| equal(*key, &old, value))
                    })
        })
    }

    // Use the same resolved spellings as the other ODF style writers.
    pub(crate) fn paint_tag<'a>(
        &self,
        xml: &'a str,
        style: &crate::scene::AutomaticStyle,
        tags: &'a litchi_odf_common::drawing::style::StyleTags,
    ) -> Option<&'a str> {
        let raw = xml.get(style.range())?;
        let range = self.paragraph_paint(raw)?;
        tags.get(style.range.start + range.start)
            .or_else(|| raw.get(range))
    }

    // Resolve the paragraph style's own bindings and any declarations on
    // its properties child. Extension prefixes need not be on the root.
    pub(crate) fn paragraph_paint(&self, xml: &str) -> Option<std::ops::Range<usize>> {
        use litchi_odf_common::namespace::{LOEXTNS, STYLENS};
        use quick_xml::{
            NsReader,
            events::Event,
            name::{Namespace, PrefixDeclaration, ResolveResult},
        };
        if !xml.contains("graphic-properties") {
            return None;
        }
        let mut reader = NsReader::from_str(xml);
        for (prefix, uri) in [
            (&self.prefixes.loext, LOEXTNS),
            (&self.prefixes.style, STYLENS),
        ] {
            if let Some(prefix) = prefix {
                reader
                    .resolver_mut()
                    .add(
                        PrefixDeclaration::Named(prefix.as_bytes()),
                        Namespace(uri.as_bytes()),
                    )
                    .ok()?;
            }
        }
        let mut depth = 0usize;
        loop {
            let start = reader.buffer_position() as usize;
            let (ns, event) = reader.read_resolved_event().ok()?;
            match event {
                Event::Start(tag) | Event::Empty(tag)
                    if depth == 1
                        && tag.local_name().as_ref() == b"graphic-properties"
                        && matches!(ns, ResolveResult::Bound(u) if u.as_ref() == LOEXTNS.as_bytes() || u.as_ref() == STYLENS.as_bytes()) =>
                {
                    return Some(start..reader.buffer_position() as usize);
                },
                Event::Start(_) => depth += 1,
                Event::End(_) => depth = depth.checked_sub(1)?,
                Event::Eof => return None,
                _ => {},
            }
        }
    }

    /// Read the object's automatic graphic or presentation style on demand.
    #[must_use]
    pub fn graphic_properties<'a>(
        &'a self,
        xml: &'a str,
        styles: &'a AutomaticStyles,
        object: &Object,
    ) -> Option<GraphicProperties<'a>> {
        let family = self.graphic_family(xml, object)?;
        let tag = object
            .style_name()
            .and_then(|name| styles.get(family, name))
            .and_then(|base| {
                base.projected
                    .as_deref()
                    .or_else(|| xml.get(self.graphic_tag(xml, base)?))
            });
        let paint = object
            .text_style_name()
            .and_then(|name| styles.get("paragraph", name))
            .and_then(|base| self.paint_tag(xml, base, &styles.tags));
        if tag.is_none() && paint.is_none() {
            return None;
        }
        Some(GraphicProperties {
            prefixes: &self.prefixes,
            tag: tag.unwrap_or_default(),
            paint,
        })
    }
}
