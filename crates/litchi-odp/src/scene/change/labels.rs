//! Accessible text on drawing shapes.
use super::{
    Encoded, Fragment, Object, ObjectKind, Planner, Result, escape_attribute, missing, unsupported,
};
use crate::scene::{FrameContent, parts};

impl Object {
    /// Whether the SVG title and description, respectively, can be
    /// replaced without losing child markup or a second label.
    #[must_use]
    pub fn editable_labels(&self) -> [bool; 2] {
        self.protected_labels.map(|protected| !protected)
    }
}

impl Planner<'_> {
    pub(super) fn labels(&mut self, shape: &Object, values: [Option<&str>; 2]) -> Result<()> {
        let mut added = String::new();
        for (i, label) in [&shape.title, &shape.description].into_iter().enumerate() {
            let Some(value) = values[i] else { continue };
            if i == 1
                && shape.content() == FrameContent::Image
                && label.is_none()
                && shape.title() == Some(value)
                && values[0].is_none_or(|title| title == value)
            {
                // Without a description, alt reads the title. A simultaneous
                // title change needs a real description to keep the old alt.
                continue;
            }
            if let Some(child) = label {
                if child.text.as_ref() == value {
                    continue;
                }
                if !shape.editable_labels()[i] {
                    return Err(unsupported("use a single SVG label without child markup"));
                }
                let tag = parts::start_tag(self.xml, child.range.clone())
                    .ok_or_else(|| missing("drawing label"))?;
                self.replace_element(
                    child.range.clone(),
                    tag,
                    &Encoded {
                        markup: escape_attribute(value),
                        plain: true,
                    },
                )?;
            } else {
                // A group or shape can shadow the root's SVG prefix.
                // Keep the existing picture and table alt markup.
                let (svg, binding) = match (&self.scene.prefixes.svg, shape.content()) {
                    (Some(prefix), FrameContent::Image | FrameContent::Table)
                        if i == 1 || shape.content() == FrameContent::Table =>
                    {
                        (prefix.as_str(), "")
                    },
                    _ => (
                        "svg",
                        r#" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0""#,
                    ),
                };
                let local = ["title", "desc"][i];
                added.push_str(&format!(
                    "<{svg}:{local}{binding}>{}</{svg}:{local}>",
                    escape_attribute(value)
                ));
            }
        }
        if added.is_empty() {
            return Ok(());
        }
        if shape.empty {
            return self.expand(shape.range(), &added);
        }
        // Frames put labels after their content. Other shapes put them
        // before listeners, paragraphs and enhanced geometry.
        let mut at = shape.start_tag.end;
        if shape.kind == ObjectKind::Frame {
            for (name, child) in parts::direct_children(self.xml, shape) {
                if matches!(name.as_str(), "desc" | "contour-path" | "contour-polygon") {
                    break;
                }
                at = child.end;
            }
        } else if let Some(title) = &shape.title {
            at = title.range.end;
        } else if let Some(description) = &shape.description {
            at = description.range.start;
        }
        self.push(at..at, Fragment::Markup(added));
        Ok(())
    }
}
