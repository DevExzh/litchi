//! Paragraph properties lost when replay replaces a complete text body.

use super::{ElementKind, Node, children};

pub(super) fn has_paragraph_formatting(shape: &Node<'_>) -> bool {
    matches!(
        shape.kind(),
        ElementKind::Shape | ElementKind::Title | ElementKind::Placeholder | ElementKind::Notes
    ) && children(shape).flatten().any(|node| {
        let Some(p) = node.as_pptx().and_then(|n| n.paragraph()) else {
            return false;
        };
        let props = &p.properties;
        props.level.is_some()
            || props.indent.is_some()
            || props.margin_left.is_some()
            || props.margin_right.is_some()
            || props.line_spacing.is_some()
            || props.bullet.is_some()
            || props.tab_stops.is_some()
            || props
                .default_run
                .as_ref()
                .is_some_and(|r| r.language.is_some())
    })
}
