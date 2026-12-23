//! Impress stores area paint a second time in the paragraph style
//! referenced by draw:text-style-name. Individual fields there override
//! the drawing style. The outline and text insets remain drawing properties.

use super::{AutomaticStyles, Object, property_value};
use crate::scene::{AutomaticStyle, Prefixes, Scene};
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
    paint: Option<&'a str>,
}

impl GraphicProperties<'_> {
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
        super::property(self.tag, prefix, local)
    }

    pub(crate) fn matches(&self, key: Attr, value: &str) -> bool {
        let Some((prefix, local)) = self.prefixes.graphic_name(key) else {
            return false;
        };
        property_value(self.tag, prefix, local).is_some_and(|current| equal(key, &current, value))
    }
}

impl Scene {
    pub(crate) fn paragraph_paint<'a>(
        &self,
        xml: &'a str,
        base: &AutomaticStyle,
    ) -> Option<(&'static str, &'a str)> {
        let body = base.start_tag.end..base.range.end;
        for kind in ["loext:graphic-properties", "graphic-properties"] {
            if let Some(range) = self.properties_tag(xml, body.clone(), kind) {
                return Some((kind, &xml[range]));
            }
        }
        None
    }

    /// Read the object's automatic graphic or presentation style on demand.
    #[must_use]
    pub fn graphic_properties<'a>(
        &'a self,
        xml: &'a str,
        styles: &AutomaticStyles,
        object: &Object,
    ) -> Option<GraphicProperties<'a>> {
        let family = self.graphic_family(xml, object)?;
        let tag = object
            .style_name()
            .and_then(|name| styles.get(family, name))
            .and_then(|base| self.graphic_tag(xml, base))
            .and_then(|range| xml.get(range));
        let paint = object
            .text_style_name()
            .and_then(|name| styles.get("paragraph", name))
            .and_then(|base| self.paragraph_paint(xml, base))
            .map(|(_, tag)| tag);
        tag.or(paint)?;
        Some(GraphicProperties {
            prefixes: &self.prefixes,
            tag: tag.unwrap_or_default(),
            paint,
        })
    }
}
