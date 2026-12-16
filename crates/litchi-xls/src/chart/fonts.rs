//! Font references in chart sheets and embedded charts. Worksheet editing keeps the chart
//! bytes intact, but adding a global font can change what those bytes mean.

use super::Limits;
use super::frt::wrapper::{FRT_WRAPPER_RECORD_TYPE, Wrapper};
use super::package::{is_chart_bof, ranges_with};
use super::wire::*;
use crate::Result;

const LEGEND_EXCEPTION: u16 = 0x1043;
const AL_RUNS: u16 = 0x1050;
const FBI2: u16 = 0x1068;
const FRT_FONT_LIST: u16 = 0x085a;

/// A failed scan makes *allocation* unsafe. The caller may still reuse an
/// existing font, which leaves every chart index unchanged.
pub(crate) fn visit_fonts(input: &[u8], mut visit: impl FnMut(u16)) -> Result<()> {
    let records = ranges_with(input, Limits::default().max_records_per_chart)?;
    let [first, body @ .., last] = records.as_slice() else {
        return invalid(BOF, "incomplete chart substream");
    };
    let header = &input[first.body_start..first.body_end];
    if first.kind != BOF
        || header.len() != 16
        || !is_chart_bof(header)
        || last.kind != EOF
        || last.body_start != last.body_end
    {
        return invalid(BOF, "expected a complete BIFF8 chart substream");
    }

    let mut depth = 0usize;
    let mut chart = false;
    let mut iter = body.iter().peekable();
    while let Some(record) = iter.next() {
        let payload = &input[record.body_start..record.body_end];
        match record.kind {
            CHART => {
                if chart || depth != 0 || iter.peek().is_none_or(|r| r.kind != BEGIN) {
                    return invalid(CHART, "ambiguous chart group");
                }
                exact(payload, 16, CHART)?;
                chart = true;
            },
            BEGIN => {
                exact(payload, 0, BEGIN)?;
                depth += 1;
            },
            END => {
                exact(payload, 0, END)?;
                depth = depth
                    .checked_sub(1)
                    .ok_or_else(|| invalid_error(END, "unmatched chart End"))?;
            },
            // Only the selection flag is used in a chart's short Window2.
            crate::view::WINDOW2_RECORD_TYPE if depth == 0 => {
                exact(payload, 10, record.kind)?;
            },
            crate::comments::TXO_TYPE => {
                let parts = std::iter::from_fn(|| iter.next_if(|r| r.kind == CONTINUE))
                    .map(|r| &input[r.body_start..r.body_end]);
                crate::comments::visit_txo_fonts(payload, parts, &mut visit)?;
            },
            FRT_WRAPPER_RECORD_TYPE => {
                let wrapper = Wrapper::parse(payload)?;
                visit_record(
                    wrapper.wrapped_record_type(),
                    &wrapper.wrapped_record()[4..],
                    &mut visit,
                )?;
            },
            kind => visit_record(kind, payload, &mut visit)?,
        }
    }
    if !chart || depth != 0 {
        return invalid(CHART, "incomplete chart group");
    }
    Ok(())
}

fn visit_record(kind: u16, data: &[u8], visit: &mut impl FnMut(u16)) -> Result<()> {
    match kind {
        // LegendException contains the entry index and flags. Its optional
        // formatting follows in separate records, including any FontX.
        LEGEND_EXCEPTION => exact(data, 4, kind)?,
        FONT_X => {
            exact(data, 2, kind)?;
            visit(u16_at(data, 0)?);
        },
        crate::fbi::FBI_RECORD_TYPE | FBI2 => visit(crate::Fbi::parse(data)?.font_index()),
        // AlRuns contains FormatRun entries. FrtFontList contains FontInfo
        // entries. Both carry the FontIndex in the second word of each entry.
        AL_RUNS | FRT_FONT_LIST => {
            let offset = if kind == AL_RUNS {
                2
            } else {
                if u16_at(data, 0)? != FRT_FONT_LIST || u16_at(data, 2)? & 3 != 0 {
                    return invalid(kind, "invalid chart font list header");
                }
                8
            };
            let count = usize::from(u16_at(data, offset - 2)?);
            exact(data, offset + count * 4, kind)?;
            for entry in data[offset..].chunks_exact(4) {
                visit(u16_at(entry, 2)?);
            }
        },
        LABEL => {
            // A plain cached string cannot contain formatting runs.
            let text = data
                .get(6..)
                .ok_or_else(|| invalid_error(LABEL, "short chart label"))?;
            parse_xl_unicode_string(text)?;
        },
        SERIES_TEXT => {
            parse_short_text(data)?;
        },
        // Chart-local FontX indices are relative to the end of the global
        // table. Even a valid local reference can shift on a global append.
        crate::font::FONT_RECORD_TYPE => return invalid(kind, "chart-local font table"),
        // Records with no workbook font references. An unrecognized record
        // or an unconsumed continuation leaves the font inventory incomplete.
        // Sheet settings, print records and drawing containers.
        0x0012 | 0x0014 | 0x0015 | 0x0026..=0x0029 | 0x0033 | 0x004d => {},
        OBJ | 0x0083 | 0x0084 | 0x00a0 | 0x00a1 | 0x00ec => {},
        // Future record headers, axes, layouts and XML properties.
        0x0850 | 0x0852..=0x0856 | DATA_LAB_EXT | DATA_LAB_EXT_CONTENTS => {},
        0x089c..=0x089e | 0x08a4..=0x08a7 | 0x08c9..=0x08cb => {},
        // Series, geometry, axes and cached data.
        0x1001 | SERIES | DATA_FORMAT | LINE_FORMAT | MARKER_FORMAT | AREA_FORMAT => {},
        PIE_FORMAT | 0x100c | CHART_FORMAT | LEGEND | SERIES_LIST => {},
        BAR | LINE | PIE | AREA | SCATTER | RADAR | SURFACE | RADAR_AREA | BOP_POP => {},
        CRT_LINE | AXIS | TICK | VALUE_RANGE | CAT_SER_RANGE | AXIS_LINE | CRT_LINK => {},
        DEFAULT_TEXT | TEXT | OBJECT_LINK | FRAME | PLOT_AREA | DROP_BAR => {},
        crate::chart_3d::CHART_3D_RECORD_TYPE | AXIS_PARENT | SHT_PROPS | SER_TO_CRT => {},
        AXES_USED | SERIES_PARENT | SERIES_FORMAT | 0x104b | 0x104e | 0x104f => {},
        BRAI | 0x105b | 0x1062 | BAR_SHAPE | PLOT_GROWTH | 0x1066 => {},
        0x0200 | BLANK | NUMBER | SI_INDEX => {},
        _ => return invalid(kind, "unrecognized chart record"),
    }
    Ok(())
}
