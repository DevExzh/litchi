//! Joining text uses the native paragraph terminators as separators. Their
//! formatting runs already include the trailing mark in each textbox.
use super::{Grid, MAX_SLOTS, Result, TEXT, TableShape, blank, unique, unsupported, wire, word};
use crate::RecordType as T;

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
            super::rewrite::removable(part.shape)?;
            boxes[(r - y) * (right - x) + c - x] = Some(unique(part.shape, &[TEXT])?);
        }
    }
    let first = boxes[0].ok_or_else(unsupported)?;
    let mut pf = Vec::new();
    let mut cf = Vec::new();
    let mut specs = Vec::new();
    let mut text = String::new();
    for body in boxes.into_iter().flatten() {
        let bytes = blank::find_nested(body, &[T::TextBytesAtom as u16])?;
        let chars = blank::find_nested(body, &[T::TextCharsAtom as u16])?;
        let value = match (bytes, chars) {
            (Some(b), None) => wire::payload(b)?.iter().copied().map(char::from).collect(),
            (None, Some(c)) => {
                let (units, rest) = wire::payload(c)?.as_chunks::<2>();
                if !rest.is_empty() {
                    return Err(unsupported());
                }
                char::decode_utf16(units.iter().copied().map(u16::from_le_bytes))
                    .collect::<std::result::Result<String, _>>()
                    .map_err(|_| unsupported())?
            },
            (None, None) => continue,
            _ => return Err(unsupported()),
        };
        if value.is_empty() {
            continue;
        }
        if !text.is_empty() {
            text.push('\r')
        }
        text.push_str(&value);
        let len = value.encode_utf16().count() + 1;
        if let Some(style) = blank::find_nested(body, &[T::StyleTextPropAtom as u16])? {
            let bytes = wire::payload(style)?;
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
        if let Some(info) = blank::find_nested(body, &[T::TextSpecInfoAtom as u16])? {
            specs.extend(wire::payload(info)?);
        } else {
            specs.extend((len as u32).to_le_bytes());
            specs.extend([0; 4]);
        }
    }
    crate::text_edit::check_slide_text_bytes(if text.is_ascii() {
        text.len()
    } else {
        text.encode_utf16().count() * 2
    })?;
    let kind = word(unique(first, &[T::TextHeaderAtom as u16])?, 8)?;
    let body =
        crate::writer::escher::build_client_textbox(&text, kind).map_err(|_| unsupported())?;
    pf.extend(cf);
    let mut body = blank::replace_nested(&body, &[T::StyleTextPropAtom as u16], &pf)?;
    body.extend(wire::encode(T::TextSpecInfoAtom as u16, 0, 0, &specs)?);
    if let Some(ruler) = blank::find_nested(first, &[T::TextRulerAtom as u16])? {
        body.extend(ruler)
    }
    let size = (body.len() - 8) as u32;
    body[4..8].copy_from_slice(&size.to_le_bytes());
    Ok(Some(body))
}
