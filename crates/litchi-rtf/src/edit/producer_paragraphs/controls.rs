//! Find the body mark independently of destination text and emit only the
//! properties that change. A group keeps inherited state on the next paragraph.

use super::{Error, Package, scope::Scope};
use crate::edit::{self, BoundedVec, ParagraphLayout};
use crate::types::Paragraph;
use crate::write::Writer;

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
    let (layout, _) = edit::paragraph_format::layout_controls(
        *before,
        ParagraphLayout::from_raw(before),
        ParagraphLayout::from_raw(after),
    )?;
    let b = before.shading;
    let a = after.shading;
    let replaces = |old: &crate::Border, new: &crate::Border| old != new && old.is_visible();
    let (x, y) = (&before.borders, &after.borders);
    let reset = before.paragraph_style != after.paragraph_style
        || layout.iter().any(|c| c.control.is_empty())
        || (before.direction.is_some() && after.direction.is_none())
        || (before.tab_stops != after.tab_stops && !before.tab_stops.is_empty())
        || (a != b
            && (b.background_color.is_some() && a.background_color.is_none()
                || b.foreground_color.is_some() && a.foreground_color.is_none()
                || b.amount.is_some() && a.amount.is_none()
                || b.pattern != a.pattern))
        || replaces(&x.top, &y.top)
        || replaces(&x.left, &y.left)
        || replaces(&x.right, &y.right)
        || replaces(&x.bottom, &y.bottom)
        || replaces(&x.bar, &y.bar)
        || replaces(&x.between, &y.between);
    if reset {
        if scope.active.unsafe_reset {
            return Err(Error::unsupported_source(
                "RTF paragraph reset would discard unmodeled controls",
            ));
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
        let mut delta = Paragraph::default();
        if before.alignment != after.alignment {
            delta.alignment = after.alignment;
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
        let d = &mut delta.borders;
        for (target, old, new) in [
            (&mut d.top, &x.top, &y.top),
            (&mut d.left, &x.left, &y.left),
            (&mut d.bottom, &x.bottom, &y.bottom),
            (&mut d.right, &x.right, &y.right),
            (&mut d.between, &x.between, &y.between),
            (&mut d.bar, &x.bar, &y.bar),
        ] {
            if old != new {
                *target = *new;
            }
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
