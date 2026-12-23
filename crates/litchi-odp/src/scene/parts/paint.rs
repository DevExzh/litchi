//! Impress stores area paint a second time in the paragraph style
//! referenced by draw:text-style-name. Individual fields there override
//! the drawing style. The outline and text insets remain drawing properties.

use super::{AutomaticStyles, Object, property_value};
use crate::scene::{Prefixes, Scene};
use litchi_odf_common::drawing::GraphicAttribute as Attr;

pub(crate) fn area(key: Attr) -> bool {
    matches!(key, Attr::Fill | Attr::FillColor | Attr::Opacity)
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
    paint: Option<(&'a str, &'a str)>,
}

impl GraphicProperties<'_> {
    /// The local value, without applying defaults from the master.
    #[must_use]
    pub fn get(&self, key: Attr) -> Option<String> {
        let (prefix, local) = self.prefixes.graphic_name(key)?;
        if area(key)
            && let Some(value) = self
                .paint
                .and_then(|(tag, draw)| property_value(tag, draw, local))
        {
            return Some(value.into_owned());
        }
        super::property(self.tag, prefix, local)
    }

    pub(crate) fn matches(&self, key: Attr, value: &str) -> bool {
        let Some((prefix, local)) = self.prefixes.graphic_name(key) else {
            return false;
        };
        property_value(self.tag, prefix, local)
            .or_else(|| {
                let (tag, draw) = self.paint?;
                if !area(key) {
                    return None;
                }
                property_value(tag, draw, local)
            })
            .is_some_and(|current| equal(key, &current, value))
    }
}

impl Scene {
    /// Whether the content root binds the style and XSL-FO names for picture cropping.
    #[must_use]
    pub fn can_write_clip(&self) -> bool {
        self.prefixes.style.is_some() && self.prefixes.fo.is_some()
    }

    // Resolve the paragraph style's own bindings and any declarations on
    // its properties child. Extension prefixes need not be on the root.
    pub(crate) fn paragraph_paint<'a>(
        &self,
        xml: &'a str,
    ) -> Option<(std::ops::Range<usize>, &'a str)> {
        use litchi_odf_common::namespace::{DRAWNS, LOEXTNS, STYLENS};
        use quick_xml::{
            NsReader,
            events::Event,
            name::{Namespace, PrefixDeclaration, QName, ResolveResult},
        };
        if !xml.contains("graphic-properties") {
            return None;
        }
        let mut reader = NsReader::from_str(xml);
        for (prefix, uri) in [
            (&self.prefixes.loext, LOEXTNS),
            (&self.prefixes.style, STYLENS),
            (&self.prefixes.draw, DRAWNS),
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
                    let range = start..reader.buffer_position() as usize;
                    for (key, _) in super::raw_attributes(xml[range.clone()].as_bytes()) {
                        let (ns, local) = reader.resolver().resolve_attribute(QName(key));
                        if matches!(local.as_ref(), b"fill" | b"fill-color" | b"opacity")
                            && matches!(ns, ResolveResult::Bound(u) if u.as_ref() == DRAWNS.as_bytes())
                        {
                            let (prefix, _) = std::str::from_utf8(key).ok()?.split_once(':')?;
                            return Some((range, prefix));
                        }
                    }
                    return None;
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
            .and_then(|base| xml.get(base.range()))
            .and_then(|raw| {
                self.paragraph_paint(raw)
                    .map(|(range, draw)| (&raw[range], draw))
            });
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
