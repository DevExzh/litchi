//! Accessible text on drawing objects.
use super::{Fragment, Object, Planner, Result, escape_attribute, missing};
use crate::scene::parts;

impl Planner<'_> {
    // ODF places the title after replacement images and before the description.
    pub(super) fn frame_title(&mut self, frame: &Object, value: &str, desc: bool) -> Result<()> {
        let (local, old) = if desc {
            ("desc", frame.description())
        } else {
            ("title", frame.title())
        };
        if old == Some(value) {
            return Ok(());
        }
        let (svg, binding) = match &self.scene.prefixes.svg {
            Some(prefix) => (prefix.as_str(), ""),
            None => (
                "svg",
                r#" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0""#,
            ),
        };
        let children = parts::direct_children(self.xml, frame);
        let mut range = frame.start_tag.end..frame.start_tag.end;
        for (name, child) in children {
            if name == local && old.is_some() {
                let tag = parts::start_tag(self.xml, child.clone())
                    .ok_or_else(|| missing("frame description"))?;
                return self.replace_element(
                    child,
                    tag,
                    &super::Encoded {
                        markup: escape_attribute(value),
                        plain: true,
                    },
                );
            }
            if matches!(name.as_str(), "desc" | "contour-path" | "contour-polygon") {
                break;
            }
            range = child.end..child.end;
        }
        self.push(
            range,
            Fragment::Markup(format!(
                "<{svg}:{local}{binding}>{}</{svg}:{local}>",
                escape_attribute(value)
            )),
        );

        Ok(())
    }
}
