//! Rewrite the cell and divider shapes and publish the updated drawing counts.
use super::{
    DG, DRAWING, FDG, FSP, GROUP, Grid, MAX_SLOTS, Part, Position, SHAPE, Site, TEXT, TableChange,
    blank, edges, invalid, options, unique, unsupported, wire, word,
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

// PowerPoint copies the paragraph and character exceptions at the final
// paragraph mark, including when the new cell has no text. Do not copy
// the source's hyperlinks, fields or other ranges.
fn inserted_textbox(template: &[u8], text: &str) -> Result<Vec<u8>> {
    use super::join::atom;
    let source = unique(template, &[TEXT])?;
    let header = blank::find_nested(source, &[RecordType::TextHeaderAtom as u16])?;
    let kind = header
        .map(|record| word(record, 8))
        .transpose()?
        .unwrap_or(4);
    let mut body =
        crate::writer::escher::build_client_textbox(text, kind).map_err(|_| unsupported())?;
    let style = RecordType::StyleTextPropAtom as u16;
    if let Some(bytes) = atom(source, RecordType::StyleTextPropAtom)? {
        let coverage = if let Some(chars) = atom(source, RecordType::TextCharsAtom)? {
            chars.len() / 2 + 1
        } else {
            atom(source, RecordType::TextBytesAtom)?
                .unwrap_or_default()
                .len()
                + 1
        };
        if let Some((pf, cf, _)) = crate::StyleTextPropAtom::frame_runs(bytes, coverage)
            && let (Some((_, p)), Some((_, c))) = (pf.last(), cf.last())
        {
            let count = (text.encode_utf16().count() as u32 + 1).to_le_bytes();
            let runs = [&count[..], &p[4..], &count[..], &c[4..]].concat();
            body = blank::replace_nested(&body, &[style], &runs)?;
        }
    }
    if let Some(ruler) = blank::find_nested(source, &[RecordType::TextRulerAtom as u16])? {
        body.extend_from_slice(ruler);
        let len = (body.len() - wire::HEADER_LEN) as u32;
        body[4..8].copy_from_slice(&len.to_le_bytes());
    }
    Ok(body)
}

/// Reject dependencies on a disappearing cell.
pub(super) fn removable(cell: &[u8]) -> Result<&[u8]> {
    let body = unique(cell, &[TEXT])?;
    for record in wire::children(body)? {
        let record = record?;
        let kind = RecordType::from(wire::record_type(record)?);
        match kind {
            RecordType::TextHeaderAtom
            | RecordType::TextBytesAtom
            | RecordType::TextCharsAtom
            | RecordType::TextSpecInfoAtom
            | RecordType::TextRulerAtom
            | RecordType::StyleTextPropAtom => {},
            RecordType::InteractiveInfo | RecordType::TextInteractiveInfoAtom => {
                return Err(Error::Refused(Refusal::UnsupportedElement {
                    element: "table cell",
                    reason: "remove the cell's link in PowerPoint before deleting or merging it",
                }));
            },
            _ => return Err(unsupported()),
        }
    }
    Ok(body)
}

pub(super) fn rewrite(
    slide: &[u8],
    document: &[u8],
    site: &Site<'_>,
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
    let table = site.table;
    let original = site.select(group)?;
    let mut grid = Grid::read(original, table)?;
    let mut inserted = None;
    let mut released = Vec::new();
    let mut joined = None;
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
            let (w, h) = table.cell_span(r, c).ok_or_else(unsupported)?;
            if (w, h) == (1, 1) {
                joined = super::join::join(original, table, [c, r, c + columns, r + rows])?;
            } else {
                if (columns != 1 && columns != w) || (rows != 1 && rows != h) {
                    return Err(super::split_merge());
                }
                for y in (r..r + h).step_by(rows) {
                    for x in (c..c + w).step_by(columns) {
                        if (y, x) != (r, c) {
                            released.push([x, y, x + columns, y + rows]);
                        }
                    }
                }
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
            let mut crossing = grid.mirror && insert;
            if insert {
                inserted = Some((row, at));
                templates.resize(
                    if row { table.columns() } else { table.rows() },
                    (&[][..], 1),
                );
                for (r, c, w, h) in change.inserted_merges(table) {
                    let (first, span, extends) = if row { (c, w, r < at) } else { (r, h, c < at) };
                    crossing |= extends;
                    let band = &mut templates[first..first + span];
                    for (_, length) in band.iter_mut() {
                        *length = 0;
                    }
                    if !extends {
                        band[0].1 = span;
                    }
                }
            }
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
                (grid.anchor == super::ANCHOR
                    || !seeds.iter().all(|s| s.is_empty())
                    || edge
                        .checked_add(default)
                        .is_some_and(|v| v <= i32::from(i16::MAX)))
                .then_some(default)
            });
            band(sizes, pos, insert, size)?;
            // Rows grow by the following height. PowerPoint fits a new
            // column and its neighbors into the existing table width.
            if crossing && size.is_none() && !row {
                *sizes = crate::shapes::shape_enum::extents(&edges(0, sizes)?, table.width());
            }
        },
    }
    let xs = edges(grid.frame.left(), &grid.widths)?;
    let ys = edges(grid.frame.top(), &grid.heights)?;
    let (cols, rows) = (grid.widths.len(), grid.heights.len());
    if rows * cols > MAX_SLOTS {
        return Err(unsupported());
    }
    let added = released.len() + templates.iter().filter(|(_, span)| *span != 0).count();
    // All records below are slices of the original slide. Build the
    // replacement once and patch the lengths of its enclosing containers.
    let offset = |record: &[u8]| record.as_ptr() as usize - slide.as_ptr() as usize;
    let start = offset(original);
    let mut merges = Vec::new();
    let header = grid.header(xs[cols], ys[rows], site.scale)?;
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
            if part.rect[2] > part.rect[0] + 1 || part.rect[3] > part.rect[1] + 1 {
                merges.push(part.rect);
            }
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
    let reset = super::reset::Edges::plan(table, change);
    let mut borders = BTreeSet::new();
    let mut template = &[][..];
    for child in wire::children(original)?.skip(1) {
        let mut part = Grid::part(grid.xs, grid.ys, child?, table, &mut occupied)?;
        match change {
            Merge {
                row,
                column,
                rows,
                columns,
            } => {
                let (r, c) = (row.get(), column.get());
                let [x, y, right, bottom] = part.rect;
                if part.line() {
                    if !reset.clip(part, &mut emit) {
                        removed.push(word(part.shape, 16)?);
                    }
                    continue;
                }
                if x < c + columns && right > c && y < r + rows && bottom > r {
                    if released.is_empty() && (right != x + 1 || bottom != y + 1) {
                        return Err(super::split_merge());
                    }
                    if (x, y) != (c, r) {
                        removable(part.shape)?;
                        removed.push(word(part.shape, 16)?);
                        continue;
                    }
                    template = part.shape;
                    part.rect = [c, r, c + columns, r + rows];
                    if let Some(body) = &joined {
                        let mut shape = blank::replace_nested(part.shape, &[TEXT], body)?;
                        // A stale copy of the cell makes PowerPoint
                        // reject the copy of the whole table.
                        wire::drop_metro_blob(&mut shape, 0)?;
                        let anchor = wire::payload(unique(&shape, &[super::ANCHOR])?)?;
                        emit(
                            Part {
                                shape: &shape,
                                rect: part.rect,
                                anchor: anchor.as_ptr() as usize - shape.as_ptr() as usize,
                            },
                            false,
                        );
                        continue;
                    }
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
                        templates[part.rect[1 - axis]].0 = part.shape;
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
                    if !line && lo == at && hi > at + 1 {
                        let shape = super::reset::empty_cell(part)?;
                        let anchor = wire::payload(unique(&shape, &[super::ANCHOR])?)?;
                        emit(
                            Part {
                                shape: &shape,
                                rect: part.rect,
                                anchor: anchor.as_ptr() as usize - shape.as_ptr() as usize,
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
                            removable(part.shape)?;
                        }
                        removed.push(word(part.shape, 16)?);
                        continue;
                    }
                    if line && !reset.is_empty() {
                        if !reset.clip(part, &mut emit) {
                            removed.push(word(part.shape, 16)?);
                        }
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
    reset.append(&mut payload, &mut line_ids, &xs, &ys)?;
    let delta = (added + line_ids.len()) as i32 - removed.len() as i32;
    if ids
        .len()
        .checked_add_signed(delta as isize)
        .is_none_or(|n| inserted.is_some() && n >= 1024)
    {
        return Err(unsupported());
    }
    let drawing_id = u32::from(wire::record_instance(fdg)?);
    // Replacement borders need new IDs even if the net shape count falls.
    let (updated, mut next) = if !removed.is_empty() && !line_ids.is_empty() {
        let (smaller, _) = blank::resize_drawing(
            document,
            drawing_id,
            blank::Resize::Table(&ids, -(removed.len() as i32)),
        )?;
        blank::resize_drawing(
            &smaller,
            drawing_id,
            blank::Resize::AppendShapes((added + line_ids.len()) as u32),
        )?
    } else {
        blank::resize_drawing(document, drawing_id, blank::Resize::Table(&ids, delta))?
    };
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
    let mut rotate = None;
    if !released.is_empty() {
        let mut style = Vec::new();
        inherit_style(template, &mut style);
        let empty = inserted_textbox(template, "")?;
        rotate = Some(payload.len());
        for rect in released {
            crate::writer::table::append_inserted_cell(
                &mut payload,
                allocate()?,
                &empty,
                bounds(rect),
                &style,
            )
            .map_err(|_| unsupported())?;
            let [c, r, x, y] = rect;
            columns_seen[c] = true;
            rows_seen[r] = true;
            if x > c + 1 || y > r + 1 {
                merges.push(rect);
            }
        }
    }
    if let Some((row, at)) = inserted {
        let new_cells = payload.len();
        let texts = texts.unwrap_or_default();
        if texts.len() > templates.len() {
            return Err(invalid());
        }
        let mut style = Vec::new();
        for (i, (template, span)) in templates.into_iter().enumerate() {
            let (c, r) = if row { (i, at) } else { (at, i) };
            let text = texts
                .get(if row { i } else { 0 })
                .copied()
                .unwrap_or_default();
            if span == 0 {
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
                &inserted_textbox(template, text)?,
                bounds([
                    c,
                    r,
                    c + if row { span } else { 1 },
                    r + if row { 1 } else { span },
                ]),
                &style,
            )
            .map_err(|_| unsupported())?;
            if span > 1 {
                merges.push([
                    c,
                    r,
                    c + if row { span } else { 1 },
                    r + if row { 1 } else { span },
                ]);
            }
            columns_seen[c] = true;
            rows_seen[r] = true;
        }
        rotate = Some(new_cells);
    }
    for at in line_ids {
        payload[at..at + 4].copy_from_slice(&allocate()?.to_le_bytes());
    }
    if let Some(new_cells) = rotate {
        // Put new cells first in wire order so the existing dividers
        // are drawn on top. All line IDs have already been patched.
        payload[children_start..].rotate_left(new_cells - children_start);
    }
    // Readers recover the logical grid from the distinct cell origins.
    let hidden = starts[..cols + rows].contains(&false);
    if grid.mirror || hidden {
        let old = &payload[start + wire::HEADER_LEN..children_start];
        let texts = texts.unwrap_or_default();
        // PowerPoint grows native rows to fit extra lines, but shrinks the
        // entire table to fit the embedded frame. Keep it for hidden edges.
        let header = if !hidden
            && site.parents.is_empty()
            && (joined.is_some() || texts.iter().any(|s| s.contains(['\r', '\n', '\u{b}'])))
        {
            let mut native = old.to_vec();
            wire::drop_metro_blob(&mut native, 0)?;
            native
        } else {
            super::metro::update(
                old,
                table,
                super::metro::Layout {
                    widths: &grid.widths,
                    heights: &grid.heights,
                    merges: &merges,
                    change: Some(change),
                    texts,
                    scale: site.scale,
                },
            )?
        };
        let at = start + wire::HEADER_LEN;
        let to = at + header.len();
        let end = payload.len();
        let len = to + (end - children_start);
        if len > end {
            payload.resize(len, 0);
        }
        payload.copy_within(children_start..end, to);
        payload.truncate(len);
        payload[at..to].copy_from_slice(&header);
    }
    site.finish(&mut payload, [slide, drawing, dg, group, original])?;
    let at = unique(&payload, &[DRAWING, DG, FDG])?.as_ptr() as usize - payload.as_ptr() as usize
        + wire::HEADER_LEN;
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
