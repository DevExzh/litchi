//! Move the live worksheet window without changing saved custom views.
use super::{AxisShift, RawRecord, Result, SELECTION, binary, refused, rules, write_formula_u16};
use crate::view::{PANE_RECORD_TYPE, SCL_RECORD_TYPE};

const PLV: u16 = 0x088b;
const FROZEN: u16 = 0x0008;

/// A deleted position falls on the next surviving cell. A selection at
/// the far edge can stay there even if inserting would move it off-grid.
fn point(value: u16, shift: AxisShift) -> u16 {
    let (start, count, insert, limit) = rules::axis(shift);
    if value < start {
        value
    } else if insert {
        value.saturating_add(count).min((limit - 1) as u16)
    } else {
        value.saturating_sub(count).max(start)
    }
}

fn selection(
    data: &mut [u8],
    shift: AxisShift,
    index: &mut Option<usize>,
    active: &mut u16,
) -> Result<()> {
    let rows = matches!(shift, AxisShift::Rows { .. });
    let count = usize::from(binary::read_u16_le_at(data, 7)?);
    let ranges = data
        .get_mut(9..9 + 6 * count)
        .ok_or_else(|| refused("the selection is truncated. Re-save the workbook in Excel"))?;
    let (start, removed, insert, limit) = rules::axis(shift);
    for r in ranges.chunks_exact_mut(6) {
        let (first, last) = if rows {
            (binary::read_u16_le_at(r, 0)?, binary::read_u16_le_at(r, 2)?)
        } else {
            (u16::from(r[4]), u16::from(r[5]))
        };
        let edge = u32::from(last) == limit - 1 && first < last;
        let a = if first == 0 && edge {
            0
        } else {
            point(first, shift)
        };
        let b = if edge || last < start {
            last
        } else if insert {
            point(last, shift)
        } else {
            // Shift the exclusive end so a partially deleted range shrinks.
            last.saturating_sub(removed)
                .max(start.saturating_sub(1))
                .max(a)
        };
        if *index == Some(0) {
            *active = (*active).max(a).min(b);
        }
        *index = index.and_then(|i| i.checked_sub(1));
        if rows {
            write_formula_u16(r, 0, a)?;
            write_formula_u16(r, 2, b)?;
        } else {
            r[4] = a as u8;
            r[5] = b as u8;
        }
    }
    Ok(())
}

/// Copy a Window2, its optional zoom records, Pane and selections together.
/// All offsets in the edited view stay relative to the original Window2.
pub(super) fn patch(
    shift: AxisShift,
    sheet: &[u8],
    records: &[RawRecord],
    output: &mut Vec<u8>,
    start: &mut usize,
) -> Result<()> {
    let optional = records[1..]
        .iter()
        .take_while(|r| matches!(r.kind, PLV | SCL_RECORD_TYPE))
        .count();
    let Some((pane, following)) = records[1 + optional..]
        .split_first()
        .filter(|(r, _)| r.kind == PANE_RECORD_TYPE)
    else {
        return Ok(());
    };
    let window = &records[0];
    let selections = &following[..following.iter().take_while(|r| r.kind == SELECTION).count()];
    let end = selections.last().unwrap_or(pane).end;
    output.extend_from_slice(&sheet[*start..window.start]);
    let offset = output.len();
    output.extend_from_slice(&sheet[window.start..end]);
    *start = end;
    let view = &mut output[offset..];
    let upper = &mut view[4..window.end - window.start];
    let frozen = binary::read_u16_le_at(upper, 0)? & FROZEN != 0;
    let rows = matches!(shift, AxisShift::Rows { .. });
    let at = if rows { 2 } else { 4 };
    let origin = binary::read_u16_le_at(upper, at)?;
    let (line, _, _, limit) = rules::axis(shift);
    let new_origin = if origin == 0 {
        0
    } else {
        point(origin, shift).min((limit - 1) as u16 - u16::from(frozen))
    };
    write_formula_u16(upper, at, new_origin)?;
    let p = &mut view[pane.start + 4 - window.start..pane.end - window.start];
    let split_at = if rows { 2 } else { 0 };
    let scroll_at = if rows { 4 } else { 6 };
    let split = binary::read_u16_le_at(p, split_at)?;
    if split != 0 {
        let scroll = binary::read_u16_le_at(p, scroll_at)?;
        let mut moved = point(scroll, shift);
        // Split positions are in twips. Frozen positions count visible
        // lines. Editing inside that count leaves at least one frozen line.
        if frozen {
            let boundary = origin.saturating_add(split);
            let new_split = if line < boundary {
                point(boundary, shift).saturating_sub(new_origin).max(1)
            } else {
                split
            };
            write_formula_u16(p, split_at, new_split)?;
            let first = new_origin.saturating_add(new_split).min((limit - 1) as u16);
            if scroll == boundary {
                moved = first;
            }
            moved = moved.max(first);
        }
        write_formula_u16(p, scroll_at, moved)?;
    }
    // A selection may span several records with the same pane ID.
    // If deletion trims the active end, keep the cursor in the surviving range.
    let active_at = if rows { 1 } else { 3 };
    let range = |r: &RawRecord| r.start + 4 - window.start..r.end - window.start;
    for group in selections.chunk_by(|a, b| sheet.get(a.start + 4) == sheet.get(b.start + 4)) {
        let first = &view[range(&group[0])];
        let position = binary::read_u16_le_at(first, active_at)?;
        let mut active = point(position, shift);
        let (line, count, insert, _) = rules::axis(shift);
        let mut index = if !insert && position >= line && position - line < count {
            Some(usize::from(binary::read_u16_le_at(first, 5)?))
        } else {
            None
        };
        for r in group {
            selection(&mut view[range(r)], shift, &mut index, &mut active)?;
        }
        for r in group {
            write_formula_u16(&mut view[range(r)], active_at, active)?;
        }
    }
    Ok(())
}
