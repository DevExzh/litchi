//! Drawings that share the lifetime of a cell, including groups which
//! have no picture or shape index.

use super::super::{cell_positions, select_sheet};
use super::{DRAW, DrawingKind, Result, Role, descendants, is_element, locations, scan};
use crate::advanced::resolved_attribute;

/// Visit the drawings lost with a zero-based row or column. The callback
/// receives the kind, name, one-based index if addressable and anchor cell.
///
/// # Errors
/// Returns an error for malformed source XML or an unknown worksheet.
pub fn visit_line_drawings(
    xml: &str,
    sheet: &str,
    rows: bool,
    at: u32,
    visit: &mut dyn FnMut(&str, &str, Option<usize>, (u32, u32)),
) -> Result<()> {
    if !xml.contains("<draw:") && (!xml.contains(DRAW) || super::standard_prefixes(xml)) {
        return Ok(());
    }
    let spans = scan(xml)?;
    let table = select_sheet(xml, &spans, sheet)?;
    let positions = cell_positions(xml, &spans, table)?;
    let removed = |(r, c)| (if rows { r } else { c }) == at;
    let name = |i| resolved_attribute(xml, &spans, i, DRAW, "name");
    let mut indices = [0; 2];
    let mut reported = std::collections::BTreeSet::new();
    for frame in locations(xml, &spans, table, &positions) {
        let picture = frame.kind == DrawingKind::Picture;
        let index = &mut indices[usize::from(picture)];
        *index += 1;
        if let Some(cell) = frame.cell.filter(|&cell| removed(cell))
            && frame.role != Role::Preview
        {
            reported.insert(frame.span);
            if picture
                && frame.role == Role::Direct
                && spans[frame.span]
                    .parent
                    .is_some_and(|i| positions.contains_key(&i))
            {
                continue;
            }
            let kind = if picture { "picture" } else { "shape" };
            visit(
                kind,
                &name(frame.span)?.unwrap_or_default(),
                Some(*index),
                cell,
            );
        }
    }
    // A wrapper can carry a whole group or object even when no indexed
    // picture goes away. Its children share the enclosing cell's anchor.
    for (&cell, &pos) in &positions {
        if !removed(pos) {
            continue;
        }
        for (i, s) in descendants(&spans, cell) {
            if s.namespace.as_deref() != Some(DRAW) || s.local == "a" || reported.contains(&i) {
                continue;
            }
            let Some(parent) = s.parent else { continue };
            if parent != cell
                && !is_element(&spans[parent], DRAW, "a")
                && !(s.local == "g" && is_element(&spans[parent], DRAW, "g"))
            {
                continue;
            }
            let kind = match s.local.as_str() {
                "g" => "group",
                "rect" | "ellipse" | "custom-shape" => "shape",
                "frame" => descendants(&spans, i)
                    .find(|(_, child)| {
                        child.parent == Some(i)
                            && child.namespace.as_deref() == Some(DRAW)
                            && child.local != "image"
                    })
                    .map_or("frame", |(_, child)| child.local.as_str()),
                kind => kind,
            };
            visit(kind, &name(i)?.unwrap_or_default(), None, pos);
        }
    }
    Ok(())
}
