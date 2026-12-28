//! Insert worksheet pictures in document order, retaining command order at each anchor.
use super::super::{
    DrawingKind, DrawingSpec, content, drawing_element, drawing_names, drawing_spans, invalid,
    select_sheet, splice_sheet, validate_geometry,
};
use super::{Placement, Role, anchor, insert_drawing};
use litchi_core::Result;
use std::collections::HashSet;

pub(crate) fn insert(
    source: &[u8],
    sheet: &str,
    frames: &[(DrawingSpec, Placement)],
    limit: usize,
) -> Result<(Vec<u8>, Vec<(usize, usize)>)> {
    let (xml, spans) = content(source)?;
    let table = select_sheet(&xml, &spans, sheet)?;
    let mut names: HashSet<_> = drawing_names(&xml, &spans, sheet)?.into_iter().collect();
    let existing = drawing_spans(&xml, &spans, sheet, DrawingKind::Picture)?;
    let direct = &existing[..existing.partition_point(|p| p.role != Role::Nested)];
    if !direct.iter().map(|p| p.cell).is_sorted() {
        return invalid("picture anchors are out of order");
    }
    let mut order: Vec<_> = (0..frames.len()).collect();
    order.sort_unstable_by_key(|&i| (frames[i].1.cell, i));
    let mut edits = Vec::new();
    let mut positions = vec![(0, 0); frames.len()];
    let mut cells = Vec::new();
    let mut size = 0usize;
    let mut count = 0;
    // The prefix sum over wire indexes counts just the frames that already
    // existed when this command returned its path. Formatting uses the final index.
    let mut counts = vec![0usize; frames.len() + 1];
    for group in order.chunk_by(|&a, &b| frames[a].1.cell == frames[b].1.cell) {
        let cell = frames[group[0]].1.cell;
        let before = direct.partition_point(|p| p.cell <= cell);
        let mut markup = String::new();
        for &i in group {
            let (spec, placement) = &frames[i];
            if spec.name.is_empty() || !names.insert(spec.name.clone()) {
                return invalid("ODS drawing name is empty or already used on the sheet");
            }
            validate_geometry(&spec.frame)?;
            let element = drawing_element(&xml, &spans, sheet, spec, placement, true, &mut edits)?;
            size = size.saturating_add(element.len());
            if size > limit {
                return invalid("ODS picture markup exceeds the package limit");
            }
            markup.push_str(&element);
            let mut at = i;
            let mut index = before;
            while at > 0 {
                index += counts[at];
                at &= at - 1;
            }
            positions[i] = (index, before + count);
            count += 1;
            at = i + 1;
            while at < counts.len() {
                counts[at] += 1;
                at += at & at.wrapping_neg();
            }
        }
        match cell {
            Some(cell) => cells.push((cell, markup)),
            None => edits.push(insert_drawing(&xml, &spans, table, markup)?),
        }
    }
    anchor::insert_cells(&xml, &spans, table, &mut cells, None, &mut edits)?;
    Ok((splice_sheet(source, edits, limit)?, positions))
}
