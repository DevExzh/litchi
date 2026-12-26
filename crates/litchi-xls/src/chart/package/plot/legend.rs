//! Classic Excel placement and the layout and overlay used by newer readers.
use super::draft::Draft;
use super::read::{body, byte};
use super::{ChartDetails, PlotChange, Range, Result, refusal, unique};
use crate::chart::model::Chart;
use crate::chart::wire::{
    BEGIN, BRAI, CHART_FORMAT, CRT_LINK, END, LEGEND, SERIES_LIST, TEXT, i16_at, i32_at, u32_at,
};
use crate::chart_3d::CHART_3D_RECORD_TYPE as CHART_3D;

const POS: u16 = 0x104f;
const LAYOUT: u16 = 0x089d;
const CRT_ML_FRT: u16 = 0x089e;
const START_BLOCK: u16 = 0x0852;
const END_BLOCK: u16 = 0x0853;

/// The single XmlTkBool in Excel's legend XmlTkChain. The following byte
/// and the bytes between the chain and the end of the record are unused.
pub(in crate::chart) fn overlay(data: &[u8]) -> Option<bool> {
    match data.get(12..)? {
        [10, 0, 0, 0, 0, _, 15, 0, 2, _, 47, 0, value, _, _, _, _, _]
            if data.starts_with(&CRT_ML_FRT.to_le_bytes()) =>
        {
            Some(*value != 0)
        },
        _ => None,
    }
}

#[cold]
#[inline(never)]
fn unsupported() -> crate::Error {
    refusal("the existing legend needs one editable position and automatic layout")
}

// Every coordinate of Pos is a signed 16-bit field followed by two unused
// bytes. Excel usually sign-extends into them. Preserve anything else there.
fn put(draft: &mut Draft<'_>, at: usize, value: i32) -> Result<()> {
    let extended = i32_at(draft.input, at)? == i32::from(i16_at(draft.input, at)?);
    let [a, b, c, d] = value.to_le_bytes();
    if extended {
        draft.put(at, &[a, b, c, d]);
    } else {
        draft.put(at, &[a, b]);
    }
    Ok(())
}

/// The end of the record at `at` with the collection that belongs to it.
fn extent(records: &[Range], at: usize) -> usize {
    let mut depth = 0;
    let mut i = at + 1;
    while let Some(r) = records.get(i) {
        match r.kind {
            BEGIN => depth += 1,
            END if depth > 0 => depth -= 1,
            _ if depth == 0 => break,
            _ => (),
        }
        i += 1;
    }
    i
}

/// Where the legend of the first chart group goes.
fn after_view(records: &[Range]) -> Option<usize> {
    let group = records.iter().position(|r| r.kind == CHART_FORMAT)?;
    // The chart family comes first in the collection.
    let mut at = group + 2;
    let mut end = records.get(at)?.end;
    while let Some(r) = records.get(at).filter(|r| r.kind != END) {
        at = extent(records, at);
        if matches!(r.kind, CRT_LINK | SERIES_LIST | CHART_3D) {
            end = records.get(at - 1)?.end;
        }
    }
    Some(end)
}

/// Remove the legend. Its first extended record may open blocks of the chart
/// group and the chart, which the records after the legend still close.
#[inline(never)]
fn remove(draft: &mut Draft<'_>, records: &[Range]) -> Result<()> {
    let legend = unique(records, LEGEND)?;
    let at = records.iter().position(|r| r.start == legend.start);
    let at = at.ok_or_else(unsupported)?;
    let mut open = Vec::new();
    let mut end = legend.end;
    for r in records.iter().take(extent(records, at)).skip(at) {
        end = r.end;
        match r.kind {
            START_BLOCK => open.push((START_BLOCK, body(draft.input, r))),
            END_BLOCK => drop(open.pop().ok_or_else(unsupported)?),
            _ => (),
        }
    }
    draft.records(legend.start, end, &open);
    Ok(())
}

/// The corner of a legend of this size on one side of the chart.
fn place(side: u8, w: i32, h: i32) -> (i32, i32) {
    let x = match side {
        1 | 3 => 4000 - w,
        4 => 0,
        _ => (4000 - w) / 2,
    };
    let y = match side {
        1 | 2 => 0,
        0 => 4000 - h,
        _ => (4000 - h) / 2,
    };
    (x, y)
}

/// Add a legend with automatic size and position on one side of the chart.
#[inline(never)]
fn insert(draft: &mut Draft<'_>, records: &[Range], side: u8) -> Result<()> {
    let vertical = matches!(side, 1 | 3 | 4);
    let (w, h) = if vertical { (800, 1200) } else { (2000, 300) };
    let (x, y) = place(side, w, h);
    // Every coordinate fits in the low half of its field.
    let coordinates = [x, y, w, h].map(|n| [n as u8, (n >> 8) as u8, 0, 0]);
    let options = [side, 1, 15 | u8::from(vertical) << 4, 0];
    let data = [coordinates.as_flattened(), &options].concat();
    let corner = coordinates.as_flattened().get(..8).unwrap_or_default();
    let pos = [&[5, 0, 2, 0], corner, &[0; 8]].concat();
    // Centered text with automatic colors, and no linked source.
    const TEXTS: [u8; 32] = [
        2, 2, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0xb1, 0, 0x4d, 0,
        0, 0, 0, 0,
    ];
    const ORIGIN: [u8; 20] = [2, 0, 2, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0];
    let at = after_view(records).ok_or_else(unsupported)?;
    draft.records(
        at,
        at,
        &[
            (LEGEND, &data),
            (BEGIN, &[]),
            (POS, &pos),
            (TEXT, &TEXTS),
            (BEGIN, &[]),
            (POS, &ORIGIN),
            (BRAI, &[0, 1, 0, 0, 0, 0, 0, 0]),
            (END, &[]),
            (END, &[]),
        ],
    );
    Ok(())
}

#[inline(never)]
pub(super) fn patch(
    draft: &mut Draft<'_>,
    records: &[Range],
    chart: &Chart,
    details: &ChartDetails,
    change: PlotChange,
) -> Result<()> {
    let input = draft.input;
    let Some(legend) = chart.legend.as_ref() else {
        return match change {
            PlotChange::Legend(side @ 0..=4) => insert(draft, records, side),
            PlotChange::Legend(_) => Ok(()),
            _ => Err(refusal("the chart has no legend to edit")),
        };
    };
    if change == PlotChange::Legend(5) {
        return remove(draft, records);
    }
    let side = details.legend_position(legend);
    // The byte of the classic record is unused beside an extended layout,
    // but a different side there would still move the legend in LibreOffice.
    if change == PlotChange::Legend(side) && (legend.position > 4 || legend.position == side) {
        return Ok(());
    }
    let r = unique(records, LEGEND)?;
    let i = records
        .iter()
        .position(|v| v.start == r.start)
        .ok_or_else(unsupported)?;
    let [_, begin, pos, rest @ ..] = &records[i..] else {
        return Err(unsupported());
    };
    if begin.kind != BEGIN
        || pos.kind != POS
        || pos.end - pos.body_start != 20
        || legend.flags & 32 != 0
    {
        return Err(unsupported());
    }
    let mut depth = 0;
    let mut layout = None;
    let mut token = None;
    for item in rest {
        match item.kind {
            BEGIN => depth += 1,
            END if depth == 0 => break,
            END => depth -= 1,
            LAYOUT if depth == 0 && layout.replace(item).is_some() => return Err(unsupported()),
            CRT_ML_FRT if depth == 0 && token.replace(item).is_some() => return Err(unsupported()),
            _ => (),
        }
    }
    if let PlotChange::LegendOverlay(on) = change {
        let missing = || refusal("the legend has no editable Excel overlay token");
        let t = token.ok_or_else(missing)?;
        overlay(body(input, t)).ok_or_else(missing)?;
        draft.put(t.body_start + 24, &[u8::from(on)]);
        return Ok(());
    }
    let PlotChange::Legend(side @ 0..=4) = change else {
        return Err(unsupported());
    };
    let vertical = matches!(side, 1 | 3 | 4);
    let transpose = (legend.flags & 16 != 0) != vertical;
    let start = r.body_start;
    let options = byte(input, start + 18);
    // The two automatic coordinate flags change together and cancel in
    // SimpleCheckSum. The attached frame and its size remain untouched.
    if matches!(options & 12, 4 | 8) || (layout.is_none() && !matches!(legend.position, 0..=4 | 7))
    {
        return Err(unsupported());
    }
    draft.put(start + 16, &[side]);
    draft.put(
        start + 18,
        &[(options & !31) | 15 | (u8::from(vertical) << 4)],
    );
    let at = pos.body_start;
    let [5, 0, mode @ (1 | 2), 0, ..] = body(input, pos) else {
        return Err(unsupported());
    };
    // Calc uses Pos even for a docked legend when the plot has a manual
    // rectangle. On an orientation change let the application reflow the
    // entries and reserve a quarter of the chart for a side legend.
    let (mut w, mut h) = (legend.width.clamp(0, 4000), legend.height.clamp(0, 4000));
    if transpose || *mode == 2 {
        draft.put(at + 2, &[2]);
        put(draft, at + 12, 0)?;
        put(draft, at + 16, 0)?;
        if vertical {
            (w, h) = (1000, w.max(h));
        } else {
            (w, h) = (w.max(h), w.min(h));
        }
    }
    let (x, y) = place(side, w, h);
    let old = i32::from(i16_at(input, at + 4)? ^ i16_at(input, at + 8)?);
    let delta = (old ^ x ^ y) as u32;
    draft.put(start, &x.to_le_bytes());
    draft.put(start + 4, &y.to_le_bytes());
    put(draft, at + 4, x)?;
    put(draft, at + 8, y)?;
    if let Some(l) = layout {
        let data = body(input, l);
        if details.legend_layout.is_none() || data.len() != 60 || data.get(18..26) != Some(&[0; 8])
        {
            return Err(unsupported());
        }
        let checksum = u32_at(data, 12)? ^ delta;
        draft.put(l.body_start + 12, &checksum.to_le_bytes());
        draft.put(l.body_start + 16, &[(byte(data, 16) & !30) | side << 1]);
    }
    Ok(())
}
