//! Rewrite the cell and divider shapes and publish the updated drawing counts.
use super::{
    DG, DRAWING, FDG, FSP, GROUP, Grid, MAX_SLOTS, Part, Position, SHAPE, TEXT, TableChange,
    TableShape, blank, edges, finish_group, invalid, options, selected_table, split_merge, unique,
    unsupported, wire, word,
};
use crate::{
    RecordType,
    slide_order::{Error, Refusal, Result, records::Replacement},
};
use std::collections::BTreeSet;

fn band(sizes: &mut Vec<i32>, pos: Position, insert: bool, size: Option<i32>) -> Result<()> {
    let index = pos.get();
    if insert && index <= sizes.len() && sizes.len() < crate::writer::MAX_TABLE_DIMENSION {
        sizes.insert(index, size.unwrap_or(sizes[index.min(sizes.len() - 1)]));
    } else if !insert && index < sizes.len() && sizes.len() > 1 {
        sizes.remove(index);
    } else {
        return Err(invalid());
    }
    Ok(())
}

// Inherit scalar formatting only. A picture, pattern, texture or complex
// shade array cannot be represented by copying the fixed property
// entries, so such a fill is left at its default, as for a plain new
// cell, while margins and lines are still copied.
fn inherit_style(neighbor: &[u8], style: &mut Vec<u8>) {
    style.clear();
    let Some(entries) = blank::find_nested(neighbor, &[0xf00b])
        .ok()
        .flatten()
        .and_then(|opt| options(opt).ok())
    else {
        return;
    };
    let id = |entry: &[u8; 6]| u16::from_le_bytes([entry[0], entry[1]]);
    let fill = |id: u16| (0x180..=0x1bf).contains(&(id & 0x3fff));
    let faithful = !entries.iter().any(|entry| {
        let id = id(entry);
        let value = u32::from_le_bytes([entry[2], entry[3], entry[4], entry[5]]);
        fill(id)
            && (id & 0xc000 != 0
                || matches!(id, 0x186..=0x188 | 0x197)
                || (id == 0x180 && !matches!(value, 0 | 4..=9)))
    });
    for entry in entries {
        let id = id(entry);
        if (faithful || !fill(id))
            && matches!(id, 0x81..=0x88 | 0xbf | 0x180..=0x1bf | 0x1c0..=0x1c3 | 0x1cb..=0x1ce | 0x1ff)
        {
            style.extend_from_slice(entry);
        }
    }
}

/// Reject dependencies on a disappearing cell, including hidden text in
/// the merge area. Ordinary removal intentionally removes its text.
fn removable(cell: &[u8], merge: bool) -> Result<()> {
    let body = unique(cell, &[TEXT])?;
    for record in wire::children(body)? {
        let record = record?;
        let kind = RecordType::from(wire::record_type(record)?);
        match kind {
            RecordType::TextBytesAtom | RecordType::TextCharsAtom if merge && record.len() != 8 => {
                return Err(Error::Refused(Refusal::UnsupportedElement {
                    element: "table cell",
                    reason: "clear covered cells before merging",
                }));
            },
            RecordType::TextHeaderAtom
            | RecordType::TextBytesAtom
            | RecordType::TextCharsAtom
            | RecordType::TextRulerAtom
            | RecordType::StyleTextPropAtom => {},
            _ => return Err(unsupported()),
        }
    }
    Ok(())
}

// A rectangular merge has no separate shape under its anchor. When
// PowerPoint deletes the band containing that anchor, it leaves an empty
// rectangle with the remaining span. Keep its ID, cell options and ruler.
fn empty_anchor(cell: &[u8]) -> Result<Vec<u8>> {
    removable(cell, false)?;
    let body = unique(cell, &[TEXT])?;
    let kind = word(unique(body, &[RecordType::TextHeaderAtom as u16])?, 8)?;
    let mut empty =
        crate::writer::escher::build_client_textbox("", kind).map_err(|_| unsupported())?;
    if let Some(ruler) = blank::find_nested(body, &[RecordType::TextRulerAtom as u16])? {
        empty.extend_from_slice(ruler);
    }
    blank::replace_nested(cell, &[TEXT], &empty[wire::HEADER_LEN..])
}

pub(super) fn rewrite(
    slide: &[u8],
    document: &[u8],
    table: &TableShape,
    mut ids: BTreeSet<u32>,
    change: TableChange,
    size: Option<i32>,
    texts: Option<&[&str]>,
) -> Result<Replacement> {
    use TableChange::*;
    let drawing = unique(slide, &[DRAWING])?;
    let dg = unique(drawing, &[DG])?;
    let fdg = unique(dg, &[FDG])?;
    let group = unique(dg, &[GROUP])?;
    // Some producers count only the patriarch and its descendants,
    // excluding the separate background shape. Keep their convention.
    let count = word(fdg, 8)?;
    if fdg.len() != 16
        || (count as usize != ids.len()
            && (count.checked_add(1) != Some(ids.len() as u32)
                || word(unique(dg, &[SHAPE, FSP])?, 12)? & 0x400 == 0))
    {
        return Err(unsupported());
    }
    let original = selected_table(group, table)?;
    let mut grid = Grid::read(original, table)?;
    let mut inserted = None;
    let mut templates = Vec::new();
    let mut removed = Vec::new();
    let mut occupied = [false; MAX_SLOTS];
    let slots = table.rows() * table.columns();
    match change {
        Merge {
            row,
            column,
            rows,
            columns,
        } => {
            let (r, c) = (row.get(), column.get());
            if rows == 0
                || columns == 0
                || rows > table.rows().saturating_sub(r)
                || columns > table.columns().saturating_sub(c)
            {
                return Err(invalid());
            }
        },
        InsertRow(pos) | InsertColumn(pos) | RemoveRow(pos) | RemoveColumn(pos) => {
            let insert = matches!(change, InsertRow(_) | InsertColumn(_));
            let row = matches!(change, InsertRow(_) | RemoveRow(_));
            let sizes = if row {
                &mut grid.heights
            } else {
                &mut grid.widths
            };

            let at = pos.get();
            let crossing = insert
                && size.is_none()
                && table.merged_cells().any(|(r, c, w, h)| {
                    if row {
                        r < at && at < r + h
                    } else {
                        c < at && at < c + w
                    }
                });
            // If the default would overflow the short slide anchor,
            // keep the native neighboring size for blank insertions.
            let size = size.or_else(|| {
                if crossing {
                    return None;
                }
                let seeds = texts?;
                let (default, edge) = if row {
                    (sizes[0], table.top() + table.height())
                } else {
                    (
                        table.width() / sizes.len() as i32,
                        table.left() + table.width(),
                    )
                };
                (!seeds.iter().all(|s| s.is_empty()) || edge + default <= i32::from(i16::MAX))
                    .then_some(default)
            });
            band(sizes, pos, insert, size)?;
            // Rows grow by the following height. PowerPoint fits a new
            // column and its neighbors into the existing table width.
            if crossing && !row {
                *sizes = crate::shapes::shape_enum::extents(&edges(0, sizes)?, table.width());
            }
            if insert {
                inserted = Some((row, at));
                templates.resize(if row { table.columns() } else { table.rows() }, &[][..]);
            }
        },
    }
    let xs = edges(i32::from(grid.left), &grid.widths)?;
    let ys = edges(i32::from(grid.top), &grid.heights)?;
    let (cols, rows) = (grid.widths.len(), grid.heights.len());
    if rows * cols > MAX_SLOTS {
        return Err(unsupported());
    }
    let mut added = templates.len();
    // All records below are slices of the original slide. Build the
    // replacement once and patch the lengths of its enclosing containers.
    let offset = |record: &[u8]| record.as_ptr() as usize - slide.as_ptr() as usize;
    let start = offset(original);
    let end = start + original.len();
    let header = grid.header(xs[cols], ys[rows])?;
    // Room for the slide plus a typical new cell container per added cell.
    let mut payload = Vec::with_capacity(slide.len() + added * 160);
    payload.extend_from_slice(&slide[..start + wire::HEADER_LEN]);
    payload.extend(header);
    let mut starts = [false; MAX_SLOTS + 1];
    let (columns_seen, rows_seen) = starts[..cols + rows].split_at_mut(cols);
    let bounds = |[c, r, right, bottom]: [usize; 4]| [xs[c], ys[r], xs[right], ys[bottom]];
    let children_start = payload.len();
    let mut line_ids = Vec::new();
    let mut emit = |part: Part<'_>, duplicate: bool| {
        if !part.line() {
            columns_seen[part.rect[0]] = true;
            rows_seen[part.rect[1]] = true;
        }
        // Both changed fields have fixed widths. Copy the shape once,
        // preserving the record headers and every other byte verbatim.
        let at = payload.len();
        payload.extend_from_slice(part.shape);
        let shape = &mut payload[at..];
        for (edge, dst) in bounds(part.rect)
            .into_iter()
            .zip(shape[part.anchor..].chunks_exact_mut(4))
        {
            dst.copy_from_slice(&edge.to_le_bytes());
        }
        if duplicate {
            // Fill new line IDs once the number of added shapes is known.
            line_ids.push(at + 16);
        }
    };
    let mut borders = BTreeSet::new();
    for child in wire::children(original)?.skip(1) {
        let mut part = Grid::part(grid.xs, grid.ys, child?, table, &mut occupied, false)?;
        match change {
            Merge {
                row,
                column,
                rows,
                columns,
            } => {
                let (r, c) = (row.get(), column.get());
                let [x, y, right, bottom] = part.rect;
                if x < c + columns && right > c && y < r + rows && bottom > r {
                    if right != x + 1 || bottom != y + 1 {
                        return Err(unsupported());
                    }
                    if (x, y) != (c, r) {
                        removable(part.shape, true)?;
                        removed.push(word(part.shape, 16)?);
                        continue;
                    }
                    part.rect = [c, r, c + columns, r + rows];
                }
            },
            InsertRow(pos) | InsertColumn(pos) | RemoveRow(pos) | RemoveColumn(pos) => {
                let insert = inserted.is_some();
                let row = matches!(change, InsertRow(_) | RemoveRow(_));
                let axis = usize::from(row);
                let end = if row { table.rows() } else { table.columns() };
                let at = pos.get();
                let line = part.line();
                let (lo, hi) = (part.rect[axis], part.rect[axis + 2]);
                if insert {
                    if !line && (lo..hi).contains(&at.min(end - 1)) {
                        let covered = &mut templates[part.rect[1 - axis]..part.rect[3 - axis]];
                        if lo < at && at < hi {
                            // Moving only the far edge extends this cell.
                            // No new shape or ID belongs under the span.
                            added -= covered.len();
                        } else {
                            covered.fill(part.shape);
                        }
                    }
                    // A cell-side line must still end at the corner of
                    // that cell. Give the new band its own segment.
                    if line && (lo == at || (hi == end && at == end)) {
                        let mut copy = part;
                        copy.rect[axis] = at;
                        copy.rect[axis + 2] = at + usize::from(lo != hi);
                        emit(copy, true);
                    }
                    part.rect[axis] += usize::from(lo >= at);
                    part.rect[axis + 2] += usize::from(hi > at || lo == at);
                } else {
                    part.rect[axis] -= usize::from(lo > at);
                    part.rect[axis + 2] -= usize::from(hi > at);
                    if !line
                        && lo == at
                        && hi > at + 1
                        && part.rect[3 - axis] - part.rect[1 - axis] > 1
                        && table
                            .cell(part.rect[1], part.rect[0])
                            .is_some_and(|s| !s.is_empty())
                    {
                        emit(
                            Part {
                                shape: &empty_anchor(part.shape)?,
                                ..part
                            },
                            false,
                        );
                        continue;
                    }
                    // Collapse only identical dividers at the join. Distinct
                    // line styles keep their original stacking order.
                    if (lo == at && hi == at + 1)
                        || (lo == hi
                            && (at..=at + 1).contains(&lo)
                            && !borders.insert((part.rect, unique(part.shape, &[0xf00b])?)))
                    {
                        if !line {
                            removable(part.shape, false)?;
                        }
                        removed.push(word(part.shape, 16)?);
                        continue;
                    }
                }
            },
        }
        emit(part, false);
    }
    if occupied[..slots].contains(&false) {
        return Err(unsupported());
    }
    let delta = (added + line_ids.len()) as i32 - removed.len() as i32;
    if ids
        .len()
        .checked_add_signed(delta as isize)
        .is_none_or(|n| delta > 0 && n >= 1024)
    {
        return Err(unsupported());
    }
    let (updated, mut next) = blank::resize_drawing(
        document,
        u32::from(wire::record_instance(fdg)?),
        blank::Resize::Table(&ids, delta),
    )?;
    for id in removed {
        ids.remove(&id);
    }
    let mut allocate = || {
        let id = next;
        if !ids.insert(id) {
            return Err(unsupported());
        }
        next += 1;
        Ok(id)
    };
    if let Some((row, at)) = inserted {
        let new_cells = payload.len();
        let texts = texts.unwrap_or_default();
        if texts.len() > templates.len() {
            return Err(invalid());
        }
        let mut style = Vec::new();
        for (i, template) in templates.into_iter().enumerate() {
            let (c, r) = if row { (i, at) } else { (at, i) };
            let text = texts
                .get(if row { i } else { 0 })
                .copied()
                .unwrap_or_default();
            if template.is_empty() {
                if !text.is_empty() {
                    return Err(Error::Refused(Refusal::UnsupportedElement {
                        element: "table cell",
                        reason: "a merged cell covers this insertion. Omit the seed text or edit the first cell",
                    }));
                }
                continue;
            }
            if text.contains('\0') {
                return Err(invalid());
            }
            crate::text_edit::check_slide_text_bytes(if text.is_ascii() {
                text.len()
            } else {
                text.encode_utf16().count() * 2
            })?;
            inherit_style(template, &mut style);
            crate::writer::table::append_inserted_cell(
                &mut payload,
                allocate()?,
                text,
                bounds([c, r, c + 1, r + 1]),
                &style,
            )
            .map_err(|_| unsupported())?;
            columns_seen[c] = true;
            rows_seen[r] = true;
        }
        for at in line_ids {
            payload[at..at + 4].copy_from_slice(&allocate()?.to_le_bytes());
        }
        // Put new cells first in wire order so the existing dividers
        // are drawn on top. All line IDs have already been patched.
        payload[children_start..].rotate_left(new_cells - children_start);
    }
    // Readers recover the logical grid from the distinct cell origins.
    if starts[..cols + rows].contains(&false) {
        return Err(split_merge());
    }
    let new_end = finish_group(&mut payload, [slide, drawing, dg, group, original])?;
    let at = offset(fdg) + wire::HEADER_LEN;
    let at = if at >= end { at - end + new_end } else { at };
    payload[at..at + 4].copy_from_slice(
        &count
            .checked_add_signed(delta)
            .ok_or_else(invalid)?
            .to_le_bytes(),
    );
    payload[at + 4..at + 8].copy_from_slice(&ids.last().ok_or_else(unsupported)?.to_le_bytes());
    Ok(Replacement {
        slide: Some(payload),
        document: Some(updated),
    })
}
