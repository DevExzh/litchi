//! Heap and arena storage reachable from drawings in an RTF table cell.
use super::legacy_drawing::LegacyDrawingPrimitive;
use super::shape::{Shape, ShapeGroup, ShapeProperty, ShapeResult};
use std::borrow::Cow;

fn slots<T>(v: &Vec<T>) -> usize {
    v.capacity() * size_of::<T>()
}

#[expect(
    clippy::ptr_arg,
    reason = "the charge includes spare capacity of an owned string"
)]
pub(crate) fn text_bytes(text: &Cow<'_, str>) -> usize {
    match text {
        Cow::Owned(s) => s.capacity(),
        Cow::Borrowed(s) => s.len(),
    }
}

fn properties(props: &Vec<ShapeProperty<'_>>) -> usize {
    let mut bytes = slots(props);
    for p in props {
        bytes += text_bytes(&p.name) + text_bytes(&p.value);
        if let Some(binary) = &p.binary_value {
            bytes += match binary {
                Cow::Owned(v) => v.capacity(),
                Cow::Borrowed(v) => v.len(),
            };
        }
        if let Some(link) = &p.hyperlink {
            bytes += [&link.location, &link.source, &link.friendly_name]
                .into_iter()
                .flatten()
                .map(text_bytes)
                .sum::<usize>();
        }
    }
    bytes
}

pub(crate) fn drawings(shapes: &Vec<Shape<'_>>, groups: &Vec<ShapeGroup<'_>>) -> usize {
    let mut bytes = slots(shapes) + slots(groups);
    for shape in shapes {
        bytes += text_bytes(&shape.name)
            + text_bytes(&shape.text)
            + properties(&shape.properties)
            + slots(&shape.info)
            + slots(&shape.text_drawing_order)
            + slots(&shape.text_story_events)
            + drawings(&shape.text_shapes, &shape.text_shape_groups)
            + fallback(&shape.result);
    }
    for group in groups {
        bytes += text_bytes(&group.name)
            + properties(&group.properties)
            + slots(&group.info)
            + slots(&group.child_order)
            + drawings(&group.shapes, &group.groups)
            + fallback(&group.result);
    }
    bytes
}

fn fallback(result: &Option<ShapeResult<'_>>) -> usize {
    result
        .as_ref()
        .map_or(0, |r| primitive(&r.drawing.primitive))
}

fn primitive(p: &LegacyDrawingPrimitive<'_>) -> usize {
    use LegacyDrawingPrimitive::*;
    match p {
        Group { children, .. } => slots(children) + children.iter().map(primitive).sum::<usize>(),
        Callout(c) => {
            2 * size_of::<LegacyDrawingPrimitive<'_>>()
                + primitive(&c.text_box)
                + primitive(&c.polyline)
        },
        Polyline { points, .. } => slots(points),
        TextBox { text_box, .. } => {
            text_bytes(&text_box.text)
                + slots(&text_box.drawing_order)
                + slots(&text_box.story_events)
                + drawings(&text_box.shapes, &text_box.shape_groups)
        },
        Line { .. } | Arc { .. } | Rectangle { .. } | Ellipse { .. } => 0,
    }
}
