//! Edits within the whole-series SS collection, in BIFF record order.
use super::{
    AREA_FORMAT, GEL_FRAME, LINE_FORMAT, MARKER_FORMAT, Patch, Range, SERIES_FORMAT,
    SHAPE_PROPS_STREAM_RECORD_TYPE, SeriesChange, SeriesDetails, unsupported,
};
use crate::chart::GroupKind;
use crate::chart::wire::{record, u16_at};
use crate::{Palette, Result};

pub(super) fn patch(
    palette: &Palette,
    input: &[u8],
    records: &[Range],
    group: &GroupKind,
    d: &SeriesDetails,
    change: SeriesChange<'_>,
) -> Result<Patch> {
    use SeriesChange::*;
    let line = matches!(
        group,
        GroupKind::Line { .. } | GroupKind::Radar { filled: false, .. }
    ) || matches!(group, GroupKind::Scatter { flags, .. } if flags & 1 == 0);
    let kind = match change {
        Smooth(on) if line => {
            if Some(on) == d.smooth {
                return Ok((0..0, Vec::new()));
            }
            if !records.iter().any(|r| r.kind == SERIES_FORMAT) {
                let at = records
                    .iter()
                    .find(|r| matches!(r.kind, GEL_FRAME | MARKER_FORMAT | 0x0852))
                    .ok_or_else(unsupported)?
                    .start;
                return Ok((at..at, record(SERIES_FORMAT, &1u16.to_le_bytes())?));
            }
            SERIES_FORMAT
        },
        Invert(_) if matches!(group, GroupKind::Bar { .. }) => AREA_FORMAT,
        Marker(_) | MarkerColor(_) | MarkerSize(_) if line => MARKER_FORMAT,
        Color(_) if !line => AREA_FORMAT,
        Color(_) | LineWidth(_) | Dash(_) => LINE_FORMAT,
        _ => return Err(unsupported()),
    };
    let mut matches = records.iter().filter(|r| r.kind == kind);
    let r = matches.next().ok_or_else(unsupported)?;
    if matches.next().is_some() || (kind == MARKER_FORMAT && d.marker.is_none()) {
        return Err(unsupported());
    }
    let range = r.body_start..r.end;
    let original = &input[range.clone()];
    let mut v = original.to_vec();
    match change {
        Smooth(on) => v[0] = (v[0] & !1) | u8::from(on),
        Invert(on) => v[10] = (v[10] & !2) | (u8::from(on) << 1),
        Marker(n @ 0..=9) => v[8..10].copy_from_slice(&n.to_le_bytes()),
        MarkerSize(n @ 2..=72) => v[16..20].copy_from_slice(&(u32::from(n) * 20).to_le_bytes()),
        Dash(n @ 0..=4) => v[4..6].copy_from_slice(&n.to_le_bytes()),
        LineWidth(emu) => {
            let weight: i16 = match emu {
                3175 => -1,
                12700 => 0,
                25400 => 1,
                38100 => 2,
                // Excel retains the fractional width in the shape stream.
                19050 if d.shapes[0].is_some() => 0,
                28575 if d.shapes[0].is_some() => 1,
                _ => {
                    return Err(super::refusal(
                        "use a line width of 0.25, 1, 2 or 3 points; an extended line style also takes 1.5 and 2.25",
                    ));
                },
            };
            v[6..8].copy_from_slice(&weight.to_le_bytes());
        },
        Color(c) | MarkerColor(c) => {
            let (rgb, flags, index) = match kind {
                AREA_FORMAT => (0, 10, 12),
                MARKER_FORMAT => (4, 10, 14),
                _ => (0, 8, 10),
            };
            let (id, fallback) = palette.nearest(c);
            if fallback != c && (kind == MARKER_FORMAT || d.shapes[0].is_none()) {
                return Err(super::refusal(
                    "choose a workbook palette color for a series without an editable RGB shape stream",
                ));
            }
            let color = [fallback.red(), fallback.green(), fallback.blue()];
            if original[rgb..rgb + 3] != color
                || palette.color(u16_at(original, index)?) != Some(fallback)
            {
                v[rgb..rgb + 3].copy_from_slice(&color);
                v[index..index + 2].copy_from_slice(&u16::from(id).to_le_bytes());
                v[flags] &= !1;
            }
            if kind == MARKER_FORMAT {
                v[10] &= !0x10;
            }
        },
        _ => return Err(unsupported()),
    }
    if kind == LINE_FORMAT {
        if original[4..6] == [5, 0] {
            return Err(unsupported());
        }
        if v != original {
            v[8] &= !1;
            if matches!(change, Color(_)) {
                v[8] &= !8;
            }
        }
    }
    if kind == MARKER_FORMAT && v != original {
        v[10] &= !1;
    }
    if kind == AREA_FORMAT && original[8..10] != [1, 0] {
        return Err(unsupported());
    }
    // Only the line and fill, including marker colors, contribute to the
    // ShapePropsStream checksum. Marker size, symbol and flags are independent.
    if matches!(change, Color(_) | Dash(_) | LineWidth(_) | MarkerColor(_)) {
        if records.iter().any(|r| {
            r.kind == SHAPE_PROPS_STREAM_RECORD_TYPE
                && (r.end - r.body_start < 24
                    || u16_at(input, r.body_start + 12).ok()
                        == Some(u16::from(kind == MARKER_FORMAT)))
        }) {
            if kind == MARKER_FORMAT {
                return Err(unsupported());
            }
            return super::extended::patch(input, records, d, r, &v, change);
        }
        if records.iter().any(|r| r.kind == GEL_FRAME)
            && matches!(change, Color(_) | MarkerColor(_))
        {
            return Err(unsupported());
        }
    }
    Ok((range, v))
}
