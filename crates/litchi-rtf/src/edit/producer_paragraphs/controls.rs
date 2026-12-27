//! Emit only the properties that change. A group keeps inherited state on
//! the next paragraph.

use super::{Error, Package, scope::Scope};
use crate::Border;
use crate::edit::{self, BoundedVec, ParagraphLayout};
use crate::types::Paragraph;
use crate::write::Writer;

pub(super) fn sides(p: &Paragraph) -> [&Border; 6] {
    let b = &p.borders;
    [&b.top, &b.left, &b.bottom, &b.right, &b.between, &b.bar]
}

pub(super) fn sides_mut(p: &mut Paragraph) -> [&mut Border; 6] {
    let b = &mut p.borders;
    [
        &mut b.top,
        &mut b.left,
        &mut b.bottom,
        &mut b.right,
        &mut b.between,
        &mut b.bar,
    ]
}

// A new side can be appended. Replacing an existing side needs a reset.
#[inline(never)]
fn change_side(target: &mut Border, old: &Border, new: &Border) -> bool {
    if old == new {
        return false;
    }
    *target = *new;
    old.is_visible()
}

pub(super) fn controls(
    source: &Package,
    scope: &Scope,
    before: &Paragraph,
    after: &Paragraph,
    room: usize,
) -> Result<Vec<u8>, Error> {
    let mut out = BoundedVec::new(room);
    if scope.close.is_some() {
        out.append(b"{")?;
    }
    let (mut layout, _) = edit::paragraph_format::layout_controls(
        *before,
        ParagraphLayout::from_raw(before),
        ParagraphLayout::from_raw(after),
    )?;
    // These controls can turn off an inherited value without resetting
    // the paragraph's style, list marker or unmodeled formatting.
    for change in &mut layout {
        use super::Property;
        if change.control.is_empty() {
            change.control.extend_from_slice(match change.property {
                Property::KeepTogether => br"\keep0",
                Property::KeepWithNext => br"\keepn0",
                Property::PageBreakBefore => br"\pagebb0",
                _ => continue,
            });
        }
    }
    let b = before.shading;
    let a = after.shading;
    let mut delta = edit::paragraph_format::default_paragraph(source);
    // The default only belongs in the output after a reset.
    delta.widow_control = false;
    // Keep the operation that needs the reset. Other assignments in
    // the same call may be expressible without it.
    let mut reset = if before.paragraph_style != after.paragraph_style {
        Some("style")
    } else if before.list_override.is_some() && after.list_override.is_none() {
        Some("numId")
    } else if before.tab_stops != after.tab_stops && !before.tab_stops.is_empty() {
        Some("tabs")
    } else if before.direction.is_some() && after.direction.is_none() {
        Some("direction")
    } else if a != b
        && (b.background_color.is_some() && a.background_color.is_none()
            || b.foreground_color.is_some() && a.foreground_color.is_none()
            || b.amount.is_some() && a.amount.is_none()
            || b.pattern != a.pattern)
    {
        Some("shd")
    } else {
        layout
            .iter()
            .any(|c| c.control.is_empty())
            .then_some("layout")
    };
    static EDGES: [&str; 6] = [
        "border.top",
        "border.left",
        "border.bottom",
        "border.right",
        "border.between",
        "border.bar",
    ];
    for (((target, old), new), &edge) in sides_mut(&mut delta)
        .into_iter()
        .zip(sides(before))
        .zip(sides(after))
        .zip(&EDGES)
    {
        if change_side(target, old, new) {
            reset.get_or_insert(edge);
        }
    }
    if let Some(operation) = reset {
        if scope.active.unsafe_reset {
            return Err(Error::Refused(edit::Refusal::new(
                edit::RefusalKind::UnsupportedProperty,
                operation,
                "RTF paragraph reset would discard unmodeled controls",
            )));
        }
        out.append(br"\pard")?;
        write_paragraph(
            &mut out,
            after,
            scope.active.aligned || before.alignment != after.alignment,
        )?;
        if source.model().document_widow_control && !after.widow_control {
            out.append(br"\nowidctlpar")?;
        }
    } else {
        if before.alignment != after.alignment {
            delta.alignment = after.alignment;
        }
        if (before.list_override, before.list_level) != (after.list_override, after.list_level) {
            delta.list_override = after.list_override;
            delta.list_level = after.list_level;
        }
        if before.direction != after.direction {
            delta.direction = after.direction;
        }
        if before.tab_stops != after.tab_stops {
            delta.tab_stops = after.tab_stops;
        }
        if before.spacing.line != after.spacing.line
            || before.spacing.line_multiple != after.spacing.line_multiple
        {
            delta.spacing.line = after.spacing.line;
            delta.spacing.line_multiple = after.spacing.line_multiple;
        }
        if a.amount != b.amount {
            delta.shading.amount = a.amount;
        }
        if a.foreground_color != b.foreground_color {
            delta.shading.foreground_color = a.foreground_color;
        }
        if a.background_color != b.background_color {
            delta.shading.background_color = a.background_color;
        }
        write_paragraph(&mut out, &delta, before.alignment != after.alignment)?;
        if before.spacing.line_multiple && !after.spacing.line_multiple {
            out.append(br"\slmult0")?;
        }
        if before.spacing.line != 0 && after.spacing.line == 0 {
            out.append(br"\sl0")?;
        }
        for change in layout {
            out.append(&change.control)?;
        }
    }
    out.append(b" ")?;
    Ok(out.bytes)
}

fn write_paragraph(out: &mut BoundedVec, p: &Paragraph, align: bool) -> Result<(), Error> {
    let at = out.bytes.len();
    Writer::new(&mut *out)
        .shared()
        .write_paragraph_properties(p)
        .map_err(|e| out.map_io_error(e))?;
    if !align
        && let Some(offset) = out
            .bytes
            .get(at..)
            .and_then(|b| b.windows(3).position(|part| part == br"\ql"))
    {
        out.bytes.drain(at + offset..at + offset + 3);
    }
    Ok(())
}
