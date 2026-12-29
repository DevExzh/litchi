//! Simultaneous note moves. Several occupied cells can exchange notes in a sort.

use super::{VmlLimits, note_ref_span, scan, shapes, unambiguous_note_names};
use crate::{Address, Result, error::invalid, workbook::settings::splice};

pub(crate) fn notes(xml: &[u8], dest: &dyn Fn(Address) -> Address) -> Result<Vec<u8>> {
    shift_notes(xml, &|at| Some(dest(at)))
}

pub(crate) fn shift_notes(
    xml: &[u8],
    dest: &dyn Fn(Address) -> Option<Address>,
) -> Result<Vec<u8>> {
    crate::part_edit::core_edit_names(xml, &[b"commentList", b"comment"])?;
    let mut edits = Vec::new();
    for (reference, span, opening) in scan(xml)?.comments {
        let from = Address::from_a1(&reference)?;
        let Some(to) = dest(from) else {
            edits.push((span, String::new()));
            continue;
        };
        if from != to {
            let span = note_ref_span(xml, opening, &reference)
                .ok_or_else(|| invalid("ambiguous note address"))?;
            edits.push((span, to.a1()));
        }
    }
    splice(xml, edits)
}

pub(crate) fn boxes(
    xml: &[u8],
    limits: &VmlLimits,
    dest: &dyn Fn(Address) -> Address,
    single: Option<Address>,
) -> Result<Vec<u8>> {
    shift_boxes(xml, limits, &|at| Some(dest(at)), single)
}

pub(crate) fn shift_boxes(
    xml: &[u8],
    limits: &VmlLimits,
    dest: &dyn Fn(Address) -> Option<Address>,
    single: Option<Address>,
) -> Result<Vec<u8>> {
    let ambiguous = || invalid("ambiguous VML note anchor");
    let mut boxes = shapes(xml, limits)?;
    let mut edits = Vec::new();
    for shape in &mut boxes {
        let Some((r, c)) = shape.note else { continue };
        let from = Address::at(r, c)?;
        if single == Some(from) {
            return Err(ambiguous());
        }
        let Some(to) = dest(from) else {
            edits.push((std::mem::take(&mut shape.span), String::new()));
            continue;
        };
        if from == to {
            continue;
        }
        let body = &xml[shape.span.clone()];
        let updated = litchi_sheet::note::retarget_vml(
            body,
            std::iter::once((0..body.len(), shape.note)),
            from,
            to,
        )
        .ok_or_else(ambiguous)?;
        edits.push((
            shape.span.clone(),
            String::from_utf8(updated).map_err(crate::error::malformed)?,
        ));
        shape.note = Some((to.row().get(), to.column().get()));
    }
    if single.is_some() && (edits.len() != 1 || super::contains(xml, b"<!")) {
        return Err(ambiguous());
    }
    if edits.is_empty() {
        return Ok(xml.to_vec());
    }
    if !unambiguous_note_names(xml) {
        return Err(ambiguous());
    }
    let moved = splice(xml, edits)?;
    // Check every physical binding, including unrelated controls and notes.
    if !shapes(&moved, limits)?
        .iter()
        .map(|s| s.note)
        .eq(boxes.iter().filter(|s| !s.span.is_empty()).map(|s| s.note))
    {
        return Err(ambiguous());
    }
    Ok(moved)
}
