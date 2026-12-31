//! Joining text uses the native paragraph terminators as separators. Their
//! formatting runs already include the trailing mark in each textbox.
use super::{Grid, MAX_SLOTS, Result, TableShape, blank, unique, unsupported, wire};
use crate::RecordType as T;

// Return only the payload. The record reader validates the entire
// textbox and rejects duplicate atoms, including empty ones.
#[inline(never)]
pub(super) fn atom(body: &[u8], kind: T) -> Result<Option<&[u8]>> {
    Ok(blank::find_nested(body, &[kind as u16])?
        .map(wire::payload)
        .transpose()?)
}

pub(super) fn join(
    group: &[u8],
    table: &TableShape,
    [x, y, right, bottom]: [usize; 4],
) -> Result<Option<Vec<u8>>> {
    if !(y..bottom).any(|r| {
        (x..right).any(|c| (c, r) != (x, y) && table.cell(r, c).is_some_and(|t| !t.is_empty()))
    }) {
        return Ok(None);
    }
    // Inserted cells need not be in row-major wire order.
    let mut boxes = vec![None; (bottom - y) * (right - x)];
    let (xs, ys) = table.grid_edges();
    let mut visited = [false; MAX_SLOTS];
    for child in wire::children(group)?.skip(1) {
        let part = Grid::part(xs, ys, child?, table, &mut visited)?;
        let [c, r, ..] = part.rect;
        if !part.line() && (x..right).contains(&c) && (y..bottom).contains(&r) {
            boxes[(r - y) * (right - x) + c - x] = Some(super::rewrite::removable(part.shape)?);
        }
    }
    let first = boxes[0].ok_or_else(unsupported)?;
    let mut pf = Vec::new();
    let mut cf = Vec::new();
    let mut specs = Vec::new();
    // Build one UTF-16 atom directly. A TextBytesAtom omits only
    // the zero high bytes. Offsets and counts stay in UTF-16 units.
    let mut text = Vec::new();
    for body in boxes.into_iter().flatten() {
        let bytes = atom(body, T::TextBytesAtom)?;
        let chars = atom(body, T::TextCharsAtom)?;
        let Some(value) = bytes.or(chars) else {
            continue;
        };
        if value.is_empty() {
            continue;
        }
        if chars.is_some() && (bytes.is_some() || !value.len().is_multiple_of(2)) {
            return Err(unsupported());
        }
        if !text.is_empty() {
            text.extend([b'\r', 0]);
        }
        let start = text.len();
        if bytes.is_some() {
            for &b in value {
                text.extend([b, 0]);
            }
        } else {
            text.extend_from_slice(value);
        }
        crate::text_edit::check_slide_text_bytes(text.len())?;
        let len = (text.len() - start) / 2 + 1;
        if let Some(bytes) = atom(body, T::StyleTextPropAtom)? {
            let (p, c, end) =
                crate::StyleTextPropAtom::frame_runs(bytes, len).ok_or_else(unsupported)?;
            if end != bytes.len() {
                return Err(unsupported());
            }
            for (out, runs) in [(&mut pf, p), (&mut cf, c)] {
                let mut left = len;
                for (count, run) in runs {
                    left = left.checked_sub(count as usize).ok_or_else(unsupported)?;
                    out.extend(count.to_le_bytes());
                    out.extend(&run[4..]);
                }
                if left != 0 {
                    return Err(unsupported());
                }
            }
        } else {
            pf.extend((len as u32).to_le_bytes());
            pf.extend([0; 6]);
            cf.extend((len as u32).to_le_bytes());
            cf.extend([0; 4]);
        }
        if let Some(info) = atom(body, T::TextSpecInfoAtom)? {
            specs.extend_from_slice(info);
        } else {
            specs.extend((len as u32).to_le_bytes());
            specs.extend([0; 4]);
        }
    }
    if text.is_empty() {
        return Ok(None);
    }
    let mut body = unique(first, &[T::TextHeaderAtom as u16])?.to_vec();
    pf.extend(cf);
    for (kind, data) in [
        (T::TextCharsAtom, text),
        (T::StyleTextPropAtom, pf),
        (T::TextSpecInfoAtom, specs),
    ] {
        body.extend(wire::encode(kind as u16, 0, 0, &data)?);
    }
    if let Some(ruler) = blank::find_nested(first, &[T::TextRulerAtom as u16])? {
        body.extend(ruler)
    }
    Ok(Some(body))
}
