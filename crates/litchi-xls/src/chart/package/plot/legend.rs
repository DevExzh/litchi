//! Classic Excel placement and the layout and overlay used by newer readers.
use super::{ChartDetails, Patch, PlotChange, Range, Result, refusal, unique};
use crate::chart::model::Chart;
use crate::chart::wire::{BEGIN, END, LEGEND, i16_at, i32_at, u32_at};

const POS: u16 = 0x104f;
const LAYOUT: u16 = 0x089d;
const CRT_ML_FRT: u16 = 0x089e;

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

fn unsupported() -> crate::Error {
    refusal("the existing legend needs one editable position and automatic layout")
}

// Every coordinate of Pos is a signed 16-bit field followed by two unused
// bytes. Excel usually sign-extends into them. Preserve anything else there.
fn put(pos: &mut [u8], at: usize, value: i32) -> Result<()> {
    let extended = i32_at(pos, at)? == i32::from(i16_at(pos, at)?);
    let len = if extended { 4 } else { 2 };
    pos[at..at + len].copy_from_slice(&value.to_le_bytes()[..len]);
    Ok(())
}

pub(super) fn patch(
    input: &[u8],
    records: &[Range],
    chart: &Chart,
    details: &ChartDetails,
    change: PlotChange,
) -> Result<Patch> {
    if change == PlotChange::Legend(5) {
        return if chart.legend.is_none() {
            Ok((0..0, Vec::new()))
        } else {
            Err(refusal(
                "an existing XLS legend can be repositioned but cannot be removed",
            ))
        };
    }
    let legend = chart
        .legend
        .as_ref()
        .ok_or_else(|| refusal("the chart has no legend to edit"))?;
    let side = details.legend_position(legend);
    // The byte of the classic record is unused beside an extended layout,
    // but a different side there would still move the legend in LibreOffice.
    if change == PlotChange::Legend(side) && (legend.position > 4 || legend.position == side) {
        return Ok((0..0, Vec::new()));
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
        overlay(&input[t.body_start..t.end]).ok_or_else(missing)?;
        let at = t.body_start + 24;
        return Ok((at..at + 1, vec![u8::from(on)]));
    }
    let PlotChange::Legend(side @ 0..=4) = change else {
        return Err(unsupported());
    };
    let vertical = matches!(side, 1 | 3 | 4);
    let transpose = (legend.flags & 16 != 0) != vertical;
    let start = r.body_start;
    let end = layout.map_or(pos.end, |l| l.end);
    let mut bytes = input[start..end].to_vec();
    // The two automatic coordinate flags change together and cancel in
    // SimpleCheckSum. The attached frame and its size remain untouched.
    if (bytes[18] & 12 != 0 && bytes[18] & 12 != 12)
        || (layout.is_none() && !matches!(legend.position, 0..=4 | 7))
    {
        return Err(unsupported());
    }
    bytes[16] = side;
    bytes[18] = (bytes[18] & !31) | 15 | (u8::from(vertical) << 4);
    let at = pos.body_start - start;
    if !matches!(&bytes[at..at + 4], [5, 0, 1 | 2, 0]) {
        return Err(unsupported());
    }
    // Calc uses Pos even for a docked legend when the plot has a manual
    // rectangle. On an orientation change let the application reflow the
    // entries and reserve a quarter of the chart for a side legend.
    let (mut w, mut h) = (legend.width.clamp(0, 4000), legend.height.clamp(0, 4000));
    if transpose || bytes[at + 2] == 2 {
        bytes[at + 2] = 2;
        put(&mut bytes[at..], 12, 0)?;
        put(&mut bytes[at..], 16, 0)?;
        if vertical {
            (w, h) = (1000, w.max(h));
        } else {
            (w, h) = (w.max(h), w.min(h));
        }
    }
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
    let old = i32::from(i16_at(&bytes, at + 4)? ^ i16_at(&bytes, at + 8)?);
    let delta = (old ^ x ^ y) as u32;
    bytes[..4].copy_from_slice(&x.to_le_bytes());
    bytes[4..8].copy_from_slice(&y.to_le_bytes());
    put(&mut bytes[at..], 4, x)?;
    put(&mut bytes[at..], 8, y)?;
    if let Some(l) = layout {
        let at = l.body_start - start;
        if details.legend_layout.is_none()
            || l.end - l.body_start != 60
            || bytes[at + 18..at + 26] != [0; 8]
        {
            return Err(unsupported());
        }
        let checksum = u32_at(&bytes, at + 12)? ^ delta;
        bytes[at + 12..at + 16].copy_from_slice(&checksum.to_le_bytes());
        bytes[at + 16] = (bytes[at + 16] & !30) | side << 1;
    }
    Ok((start..end, bytes))
}
