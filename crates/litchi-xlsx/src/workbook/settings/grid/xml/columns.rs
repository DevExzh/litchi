//! Split or shift worksheet column property runs at a grid edit.

use super::{Attributes, Change, Edits, GridResult, INVALID, Shift, body, field, number};

pub(super) fn update(
    attr: &Attributes<'_>,
    shift: Shift<'_>,
    pending: &mut Option<Change<'_>>,
    prefix: &str,
    default_width: crate::Width,
    records: &mut super::super::order::Records,
    edits: &mut Edits,
) -> GridResult<bool> {
    let Attributes {
        xml,
        start,
        end,
        empty,
        ..
    } = *attr;
    let bytes = xml.as_bytes();
    let (lo, hi) = (attr.span(b"min")?, attr.span(b"max")?);
    let (a, b) = (
        number(field(xml, lo.clone()))?,
        number(field(xml, hi.clone()))?,
    );
    if a > b || b >= shift.limit() {
        return Err(INVALID);
    }
    if let Some(order) = shift.order() {
        records.column(order, xml, start..end, [lo, hi], (a, b), edits)?;
        return Ok(false);
    }
    if shift.insert && a < shift.at && b >= shift.at {
        // Keep the exact tag on both sides of the insertion.
        // Only the two bounds differ. Do not clone child content.
        if !empty {
            return Err("cannot split a column with child content");
        }
        edits.number(hi.clone(), shift.at - 1);
        let mut added = body::inserted(pending.take().ok_or(INVALID)?, prefix, default_width);
        if shift.at + 1 < shift.limit() {
            let offset = |r: std::ops::Range<usize>| r.start - start..r.end - start;
            let mut right = Edits::default();
            right.number(offset(lo), shift.at + 1);
            right.number(offset(hi), (b + 1).min(shift.limit() - 1));
            let tag = super::super::splice(&bytes[start..end], right.0).map_err(|_| INVALID)?;
            added.push_str(std::str::from_utf8(&tag).map_err(|_| INVALID)?);
        }
        edits.push((end..end, added));
    } else {
        if a >= shift.at
            && let Some(line) = pending.take()
        {
            edits.insert(start, line, prefix, default_width);
        }
        if let Some((first, last)) = shift.interval(a, b) {
            if first >= shift.limit() {
                return Err("column record would leave the grid");
            }
            if a != first {
                edits.number(lo, first);
            }
            if b != last {
                edits.number(hi, last.min(shift.limit() - 1));
            }
        } else {
            return Ok(true);
        }
    }
    Ok(false)
}
