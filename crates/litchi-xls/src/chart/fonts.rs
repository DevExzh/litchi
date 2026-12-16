//! Font references in chart sheets and embedded charts. Worksheet editing keeps the chart
//! bytes intact, but adding a global font can change what those bytes mean.

use super::Limits;
use super::frt::wrapper::{FRT_WRAPPER_RECORD_TYPE, Wrapper};
use super::package::{Range, is_chart_bof, ranges_with};
use super::wire::*;
use crate::Result;

const POS: u16 = 0x104f;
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
    let mut iter = body.iter().enumerate().peekable();
    while let Some((i, record)) = iter.next() {
        let payload = &input[record.body_start..record.body_end];
        match record.kind {
            CHART => {
                if chart || depth != 0 || iter.peek().is_none_or(|(_, r)| r.kind != BEGIN) {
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
                let parts = std::iter::from_fn(|| iter.next_if(|(_, r)| r.kind == CONTINUE))
                    .map(|(_, r)| &input[r.body_start..r.body_end]);
                crate::comments::visit_txo_fonts(payload, parts, &mut visit)?;
            },
            AL_RUNS => {
                let length = literal_label_length(input, &body[..i], &body[i + 1..]);
                visit_runs(payload, length, &mut visit)?;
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

/// Only a literal ATTACHEDLABEL supplies an authoritative length. A
/// SeriesText cache beside a linked or automatic label can be stale.
fn literal_label_length(input: &[u8], before: &[Range], after: &[Range]) -> Option<u16> {
    let payload = |r: &Range| &input[r.body_start..r.body_end];
    let prefix = match before {
        [rest @ .., font] if font.kind == FONT_X => rest,
        _ => before,
    };
    let [.., label, begin, pos] = prefix else {
        return None;
    };
    let [source, text, tail @ ..] = after else {
        return None;
    };
    // Exclude fAutoText and fDeleted, and require a direct text source
    // with no tokens or number format override.
    if label.kind != TEXT
        || payload(label).len() != 32
        || payload(label)[24] & 0x50 != 0
        || begin.kind != BEGIN
        || pos.kind != POS
        || payload(pos).len() != 20
        || source.kind != BRAI
        || payload(source) != [0, 1, 0, 0, 0, 0, 0, 0]
        || text.kind != SERIES_TEXT
    {
        return None;
    }
    // Stop at this label's End, allowing a nested Frame but no competing
    // source, label, rich text override or wrapped text.
    let mut depth = 0usize;
    for r in tail {
        match r.kind {
            TEXT
            | AL_RUNS
            | BRAI
            | SERIES_TEXT
            | FRT_WRAPPER_RECORD_TYPE
            | crate::chart_property_stream::RICH_TEXT_STREAM_RECORD_TYPE => return None,
            BEGIN => depth += 1,
            END if depth == 0 => {
                // The SeriesText parser validates the string on the main
                // walk. Its cch counts UTF-16 units, just like FormatRun.ich.
                return payload(text).get(2).copied().map(u16::from);
            },
            END => depth -= 1,
            _ => {},
        }
    }
    None
}

fn visit_runs(data: &[u8], mut length: Option<u16>, visit: &mut impl FnMut(u16)) -> Result<()> {
    let count = usize::from(u16_at(data, 0)?);
    exact(data, 2 + count * 4, AL_RUNS)?;
    let mut previous = None;
    for (i, entry) in data[2..].chunks_exact(4).enumerate() {
        let start = u16_at(entry, 0)?;
        if previous.is_some_and(|n| n >= start) {
            // The entries are framed but their order is ambiguous. Keep
            // every reference reserved, as for a label of unknown length.
            length = None;
        }
        previous = Some(start);
        // [MS-XLS] 2.5.132 leaves the terminal run's font undefined.
        // An empty label can render placeholder text using the run at zero.
        if start == 0 || i + 1 != count || length != Some(start) {
            visit(u16_at(entry, 2)?);
        }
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
        // A wrapped run array has no proven literal owner.
        AL_RUNS => visit_runs(data, None, visit)?,
        FRT_FONT_LIST => {
            if u16_at(data, 0)? != FRT_FONT_LIST || u16_at(data, 2)? & 3 != 0 {
                return invalid(kind, "invalid chart font list header");
            }
            let count = usize::from(u16_at(data, 6)?);
            exact(data, 8 + count * 4, kind)?;
            for entry in data[8..].chunks_exact(4) {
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
        AXES_USED | SERIES_PARENT | SERIES_FORMAT | 0x104b | 0x104e | POS => {},
        BRAI | 0x105b | 0x1062 | BAR_SHAPE | PLOT_GROWTH | 0x1066 => {},
        0x0200 | BLANK | NUMBER | SI_INDEX => {},
        _ => return invalid(kind, "unrecognized chart record"),
    }
    Ok(())
}
