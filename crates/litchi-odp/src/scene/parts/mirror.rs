//! Mirroring of custom shapes.
use super::{Object, direct_children, property_value, start_tag};
use crate::scene::{ObjectKind, Scene};
use std::ops::Range;

/// The start tag of a custom shape's `draw:enhanced-geometry`.
pub(crate) fn shape_geometry(xml: &str, object: &Object) -> Option<Range<usize>> {
    if object.kind() != ObjectKind::CustomShape {
        return None;
    }
    let (_, range) = direct_children(xml, object)
        .into_iter()
        .find(|(name, _)| name == "enhanced-geometry")?;
    start_tag(xml, range)
}

impl Scene {
    /// Whether a custom shape is mirrored from left to right and from top to
    /// bottom. `None` when the object has no geometry to mirror.
    #[must_use]
    pub fn shape_mirror(&self, xml: &str, object: &Object) -> Option<[bool; 2]> {
        if object.kind() != ObjectKind::CustomShape {
            return None;
        }
        let draw = self.prefixes.draw.as_deref()?;
        let content = xml.get(object.range())?;
        let start = content.find(&format!("<{draw}:enhanced-geometry"))?;
        let tag = content.get(start_tag(content, start..content.len())?)?;
        Some(["mirror-horizontal", "mirror-vertical"].map(|local| {
            property_value(tag, draw, local).is_some_and(|v| matches!(v.trim(), "true" | "1"))
        }))
    }
}
