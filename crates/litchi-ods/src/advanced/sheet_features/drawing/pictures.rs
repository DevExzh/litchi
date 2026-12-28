//! Insert a worksheet drawing or a picture run in document order.
use super::super::{
    DrawingKind, DrawingSpec, content, drawing_element, drawing_names, drawing_spans, invalid,
    select_sheet, splice_sheet, validate_geometry,
};
use super::{Placement, Role, anchor, insert_drawing};
use litchi_core::Result;
use std::collections::BTreeSet;

pub(crate) fn insert(
    source: &[u8],
    sheet: &str,
    frames: &[(&DrawingSpec, &Placement)],
    standard: bool,
    limit: usize,
) -> Result<(Vec<u8>, Vec<(usize, usize)>)> {
    let (xml, spans) = content(source)?;
    let table = select_sheet(&xml, &spans, sheet)?;
    let Some(&(first, _)) = frames.first() else {
        return Ok((source.to_vec(), Vec::new()));
    };
    let kind = if first.image.is_some() {
        DrawingKind::Picture
    } else {
        DrawingKind::Shape
    };
    let mut names = BTreeSet::new();
    for name in drawing_names(&xml, &spans, sheet)? {
        names.insert(name);
    }
    let existing = drawing_spans(&xml, &spans, sheet, kind)?;
    let direct = &existing[..existing.partition_point(|p| p.role != Role::Nested)];
    let sorted = direct.iter().map(|p| p.cell).is_sorted();
    if !sorted && frames.len() > 1 {
        return invalid("picture anchors are out of order");
    }
    // Dumps already arrive in sheet order. Only out-of-order commands
    // need a second order and a prefix sum for their intermediate paths.
    let mut order: Vec<_> = (0..frames.len()).collect();
    let mut previous = Vec::new();
    let mut counts = Vec::new();
    if !frames.iter().map(|(_, p)| p.cell).is_sorted() {
        let mut rows = 0;
        previous.reserve(frames.len());
        for (_, placement) in frames {
            previous.push(rows);
            if let Some((row, _)) = placement.cell {
                rows = rows.max(row.saturating_add(1));
            }
        }
        litchi_core::private::sort_by_key(&mut order, |&i| frames[i].1.cell);
        counts.resize(frames.len() + 1, 0usize);
    }
    let mut edits = Vec::new();
    let mut header = String::new();
    let mut positions = vec![(0, 0); frames.len()];
    let mut cells = Vec::new();
    let mut size = 0usize;
    let mut count = 0;
    for group in order.chunk_by(|&a, &b| frames[a].1.cell == frames[b].1.cell) {
        let cell = frames[group[0]].1.cell;
        let before = direct.partition_point(|p| p.cell <= cell);
        let mut markup = String::new();
        for &i in group {
            let (spec, placement) = frames[i];
            validate_geometry(&spec.frame)?;
            if spec.name.is_empty() || !names.insert(spec.name.clone()) {
                return invalid("ODS drawing name is empty or already used on the sheet");
            }
            let element =
                drawing_element(&xml, &spans, sheet, spec, placement, standard, &mut edits)?;
            size = size.saturating_add(element.len());
            if frames.len() > 1 && size > limit {
                return invalid("ODS picture markup exceeds the package limit");
            }
            markup.push_str(&element);
            let final_index = before + count;
            let mut index = final_index;
            if !counts.is_empty() {
                // Count earlier commands among the pictures before this one.
                index = before;
                let mut at = i;
                while at > 0 {
                    index += counts[at];
                    at &= at - 1;
                }
                at = i + 1;
                while at < counts.len() {
                    counts[at] += 1;
                    at += at & at.wrapping_neg();
                }
            }
            positions[i] = (index, final_index);
            count += 1;
        }
        match cell {
            Some((row, column)) => cells.push(anchor::Insertion {
                row,
                column,
                element: markup,
                index: group[0],
                previous_rows: previous.get(group[0]).copied().unwrap_or(0),
            }),
            // Expand an empty table only once, including both page and cell anchors.
            None if spans[table].tag_end == spans[table].end => {
                header = super::shapes_markup(&xml, &markup)
            },
            None => edits.push(insert_drawing(&xml, &spans, table, markup)?),
        }
    }
    anchor::insert_cells(&xml, &spans, table, &mut cells, None, header, &mut edits)?;
    let bytes = splice_sheet(source, edits, limit)?;
    if !sorted {
        let i = super::inserted(&bytes, sheet, kind, &first.name)?;
        positions[0] = (i, i);
    }
    Ok((bytes, positions))
}
