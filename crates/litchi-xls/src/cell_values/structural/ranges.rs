//! BIFF8 ranges at the edge of a worksheet.
use super::{
    AxisShift, EdgeCursor, Error, RefusalKind, Result, binary, edge_history, rules,
    shift_axis_point,
};
use litchi_core::patch::DiagnosticFingerprint;

#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum Kind {
    Reference = 1,
    Formula = 2,
    Merge = 3,
    Pivot,
    Span,
}

#[cold]
fn irreversible(kind: Kind) -> Error {
    Error::refused(
        RefusalKind::UnsupportedOperation,
        "edit cells",
        match kind {
            Kind::Merge => "cannot restore a merged range at the worksheet edge",
            Kind::Formula => "cannot restore a formula or defined name range at the worksheet edge",
            Kind::Reference | Kind::Span => {
                "cannot restore a range reference at the worksheet edge"
            },
            Kind::Pivot => "cannot restore a pivot range at the worksheet edge",
        },
    )
}

/// A whole axis stays whole. Excel anchors a reference's far end at the
/// last line, but moves both ends of a merge or pivot with its cells.
pub(super) fn shifted(
    first: u16,
    last: u16,
    (start, count, insert, limit): (u16, u16, bool, u32),
    kind: Kind,
) -> Result<(u16, u16)> {
    if first > last {
        return Err(Error::InvalidData("dependency range is inverted".into()));
    }
    let edge = limit - 1;
    if first == 0 && u32::from(last) == edge {
        return Ok((first, last));
    }
    let point = |n| shift_axis_point(n, start, count, insert, limit);
    let a = point(first)?;
    let pinned = match kind {
        Kind::Formula => true,
        Kind::Reference | Kind::Span => first < last,
        Kind::Merge => start > first,
        Kind::Pivot => false,
    };
    if pinned && u32::from(last) == edge {
        // The inverse would treat the result as a whole axis or a point.
        if kind == Kind::Span && (a == 0 || a == last) {
            return Err(irreversible(kind));
        }
        return Ok((a, last));
    }
    let b = point(last)?;
    // The inverse must not see a newly anchored end.
    if u32::from(b) == edge
        && (kind == Kind::Pivot && a == 0 || kind == Kind::Span && (pinned || a == 0))
    {
        return Err(irreversible(kind));
    }
    Ok((a, b))
}

pub(super) fn patch_ref8(
    range: &mut [u8],
    shift: AxisShift,
    edges: &mut EdgeCursor<'_>,
) -> Result<()> {
    patch_area(range, shift, Kind::Reference, edges)
}

pub(super) fn patch_merge(
    range: &mut [u8],
    shift: AxisShift,
    edges: &mut EdgeCursor<'_>,
) -> Result<()> {
    patch_area(range, shift, Kind::Merge, edges)
}

pub(super) fn patch_area(
    range: &mut [u8],
    shift: AxisShift,
    kind: Kind,
    edges: &mut EdgeCursor<'_>,
) -> Result<()> {
    if range.len() != 8 {
        return Err(Error::InvalidData("Ref8 payload is not eight bytes".into()));
    }
    let at = if matches!(shift, AxisShift::Rows { .. }) {
        0
    } else {
        4
    };
    let low = binary::read_u16_le_at(range, at)?;
    let high = binary::read_u16_le_at(range, at + 2)?;
    // PtgArea and PtgArea3d keep absolute/relative flags in the column words.
    let mask = if kind == Kind::Formula && at == 4 {
        0xff
    } else {
        u16::MAX
    };
    let (first, last) = (low & mask, high & mask);
    let axis = rules::axis(shift);
    if kind == Kind::Merge && u32::from(last) + 1 == axis.3 {
        let (start, count, insert, _) = axis;
        let other = 4 - at;
        let narrow = range[other..other + 2] == range[other + 2..other + 4];
        if insert && start <= first {
            return Err(merge_overflow());
        }
        if !insert
            && start >= first
            && start <= last
            && (start == first || (narrow && count >= last - first))
        {
            return Err(irreversible(kind));
        }
    }
    let (start, count, insert, limit) = axis;
    let on_edge = u32::from(last) + 1 == limit;
    let restoring = edges.restore(range, kind as u8)?;
    let (a, b) = if restoring {
        // A deletion of leading lines made this finite reference whole.
        if insert
            && start == 0
            && first == 0
            && on_edge
            && kind != Kind::Merge
            && (count < last || kind == Kind::Formula && count == last)
        {
            (count, last)
        } else if !insert && on_edge {
            let point = |value| shift_axis_point(value, start, count, false, limit);
            // A pinned Ref8 reduced to one line looks like a point.
            // Other marked areas reached the edge by moving both ends.
            if kind == Kind::Reference && first == last {
                (point(first)?, last)
            } else {
                (point(first)?, point(last)?)
            }
        } else {
            return Err(edge_history::stale());
        }
    } else {
        shifted(first, last, axis, kind)?
    };
    range[at..at + 2].copy_from_slice(&((low & !mask) | a).to_le_bytes());
    range[at + 2..at + 4].copy_from_slice(&((high & !mask) | b).to_le_bytes());
    let newly_whole = !insert && first != 0 && a == 0;
    let became_point = kind == Kind::Reference && first < last && a == b;
    let reached_edge = insert
        && !on_edge
        && match kind {
            Kind::Merge => start > first,
            Kind::Reference => first < last,
            _ => true,
        };
    if !restoring && u32::from(b) + 1 == limit && (newly_whole || became_point || reached_edge) {
        edges.remember(range, kind as u8)?;
    }
    Ok(())
}

/// An inverse can put back a deleted line inside a merge only if the
/// original set of anchored merges is still there.
pub(super) fn collect_edge_merges(
    merges: &[u8],
    moved: &[u8],
    shift: AxisShift,
    out: &mut Vec<u8>,
) -> Result<()> {
    let (start, _, _, limit) = rules::axis(shift);
    let offset = if matches!(shift, AxisShift::Rows { .. }) {
        0
    } else {
        4
    };
    for (range, after) in merges
        .as_chunks::<8>()
        .0
        .iter()
        .zip(moved.as_chunks::<8>().0)
    {
        if range == after
            && u32::from(binary::read_u16_le_at(range, offset + 2)?) + 1 == limit
            && start > binary::read_u16_le_at(range, offset)?
        {
            out.extend_from_slice(range);
        }
    }
    Ok(())
}

pub(super) fn check_restore(
    shift: AxisShift,
    merges: &[u8],
    expected: Option<&str>,
) -> Result<Option<DiagnosticFingerprint>> {
    let fingerprint = (!merges.is_empty()).then(|| DiagnosticFingerprint::of(merges));
    if rules::axis(shift).2
        && expected
            != fingerprint
                .as_ref()
                .map(DiagnosticFingerprint::as_hex)
                .as_deref()
    {
        return Err(merge_overflow());
    }
    Ok(fingerprint)
}

fn merge_overflow() -> Error {
    Error::refused(
        RefusalKind::UnsupportedOperation,
        "edit cells",
        "insertion would push a merged range outside the worksheet",
    )
}
