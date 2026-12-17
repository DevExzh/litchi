//! Font references in chart sheets and embedded charts. Worksheet editing keeps the chart
//! bytes intact, but adding a global font can change what those bytes mean.

use super::frt::wrapper::{FRT_WRAPPER_RECORD_TYPE, Wrapper};
use super::package::is_chart_bof;
use super::wire::*;
use crate::Result;
use litchi_biff::{Limits, RecordRef, Records};
use std::iter::Peekable;

const PLS: u16 = 0x004d;
const GEL_FRAME: u16 = 0x1066;
const S_BASE_REF: u16 = 0x1048;
const BOP_POP_CUSTOM: u16 = 0x1067;
const POS: u16 = 0x104f;
const LEGEND_EXCEPTION: u16 = 0x1043;
const AL_RUNS: u16 = 0x1050;
const FBI2: u16 = 0x1068;
const FRT_FONT_LIST: u16 = 0x085a;

/// A failed scan makes *allocation* unsafe. The caller may still reuse an
/// existing font, which leaves every chart index unchanged.
pub(crate) fn visit_fonts(input: &[u8], mut visit: impl FnMut(u16)) -> Result<()> {
    // Cached series can contain hundreds of thousands of frames. Borrow
    // them as we go; every frame consumes at least its four-byte header.
    let limits = Limits {
        max_records: input.len() / 4,
        max_input_bytes: input.len(),
        ..Limits::default()
    };
    let mut iter = Records::new(input, limits)?.peekable();
    let Some(first) = iter.next().transpose()? else {
        return invalid(BOF, "incomplete chart substream");
    };
    scan_chart(first, &mut iter, &mut visit, true)?;
    if iter.next().is_some() {
        return invalid(EOF, "trailing records after chart EOF");
    }
    Ok(())
}

/// Embedded charts have their own chart group and label history, but share
/// the workbook font table. Only the outer sheet can own a nested chart.
fn scan_chart<'a>(
    first: RecordRef<'a>,
    iter: &mut Peekable<Records<'a>>,
    visit: &mut impl FnMut(u16),
    allow_embedded: bool,
) -> Result<()> {
    if first.kind().get() != BOF || first.payload().len() != 16 || !is_chart_bof(first.payload()) {
        return invalid(BOF, "expected a BIFF8 chart substream");
    }

    let mut depth = 0usize;
    let mut chart = false;
    // Only the four records immediately before AlRuns can identify its label.
    let mut before = [first; 4];
    while let Some(record) = iter.next().transpose()? {
        let payload = record.payload();
        match record.kind().get() {
            EOF => {
                exact(payload, 0, EOF)?;
                if !chart || depth != 0 {
                    return invalid(CHART, "invalid chart boundary");
                }
                return Ok(());
            },
            BOF if allow_embedded && depth == 0 => {
                scan_chart(record, iter, visit, false)?;
            },
            CHART => {
                if chart
                    || depth != 0
                    || !matches!(iter.peek(), Some(Ok(r)) if r.kind().get() == BEGIN)
                {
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
                exact(payload, 10, record.kind().get())?;
            },
            // [MS-XLS] 2.4.199 and 2.4.131 continue printer settings
            // and fill properties. Other continuations need their own owner.
            PLS | GEL_FRAME => {
                while iter
                    .next_if(|r| matches!(r, Ok(r) if r.kind().get() == CONTINUE))
                    .is_some()
                {}
            },
            crate::comments::TXO_TYPE => {
                let parts = std::iter::from_fn(|| {
                    iter.next_if(|r| matches!(r, Ok(r) if r.kind().get() == CONTINUE))
                        .and_then(|r| r.ok())
                        .map(RecordRef::payload)
                });
                crate::comments::visit_txo_fonts(payload, parts, &mut *visit)?;
            },
            AL_RUNS => {
                let length = literal_label_length(&before, iter.clone());
                visit_runs(payload, length, visit)?;
            },
            // Some producers omit FrtWrapper padding for the two empty
            // delimiters. Recognize only a complete header and zero-length
            // Begin or End. Every other wrapped record needs full parsing.
            FRT_WRAPPER_RECORD_TYPE
                if matches!(payload, [0x51, 0x08, 0, 0, 0x33 | 0x34, 0x10, 0, 0]) => {},
            FRT_WRAPPER_RECORD_TYPE => {
                let wrapper = Wrapper::parse(payload)?;
                visit_record(
                    wrapper.wrapped_record_type(),
                    &wrapper.wrapped_record()[4..],
                    visit,
                )?;
            },
            kind => visit_record(kind, payload, visit)?,
        }
        before.rotate_left(1);
        before[3] = record;
    }
    invalid(EOF, "missing chart EOF")
}

/// Only a literal ATTACHEDLABEL supplies an authoritative length. A
/// SeriesText cache beside a linked or automatic label can be stale.
fn literal_label_length(
    before: &[RecordRef<'_>; 4],
    mut after: Peekable<Records<'_>>,
) -> Option<u16> {
    let [a, b, c, d] = *before;
    let (label, begin, pos) = if d.kind().get() == FONT_X {
        (a, b, c)
    } else {
        (b, c, d)
    };
    let source = after.next()?.ok()?;
    let text = after.next()?.ok()?;
    // Exclude fAutoText and fDeleted, and require a direct text source
    // with no tokens or number format override.
    if label.kind().get() != TEXT
        || label.payload().len() != 32
        || label.payload()[24] & 0x50 != 0
        || begin.kind().get() != BEGIN
        || pos.kind().get() != POS
        || pos.payload().len() != 20
        || source.kind().get() != BRAI
        || source.payload() != [0, 1, 0, 0, 0, 0, 0, 0]
        || text.kind().get() != SERIES_TEXT
    {
        return None;
    }
    // Stop at this label's End, allowing a nested Frame but no competing
    // source, label, rich text override or wrapped text.
    let mut depth = 0usize;
    for r in after {
        match r.ok()?.kind().get() {
            BOF | EOF => return None,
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
                return text.payload().get(2).copied().map(u16::from);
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
        // FrtWrapper can enclose these empty delimiters. They do not
        // change the enclosing chart's unwrapped Begin/End nesting.
        BEGIN | END => exact(data, 0, kind)?,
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
        // A pivot table range and a bit mask of secondary pie data points.
        S_BASE_REF => exact(data, 8, kind)?,
        BOP_POP_CUSTOM => {
            let points = usize::from(u16_at(data, 0)?);
            if points >= 32_000 {
                return invalid(kind, "invalid secondary pie point count");
            }
            exact(data, 3 + points / 8, kind)?;
        },
        // Chart-local FontX indices are relative to the end of the global
        // table. Even a valid local reference can shift on a global append.
        crate::font::FONT_RECORD_TYPE => return invalid(kind, "chart-local font table"),
        // Records with no workbook font references. An unrecognized record
        // or an unconsumed continuation leaves the font inventory incomplete.
        // Sheet settings, print records and drawing containers.
        0x0012 | 0x0014 | 0x0015 | 0x0026..=0x0029 | 0x0033 | PLS | GEL_FRAME => {},
        crate::protection::PASSWORD_TYPE
        | crate::protection::OBJECTPROTECT_TYPE
        | crate::protection::SCENPROTECT_TYPE => {},
        crate::vba::CODE_NAME_RECORD_TYPE
        | crate::web_pub::WEB_PUB_RECORD_TYPE
        | crate::sheet_ext::SHEET_EXT_RECORD_TYPE => {},
        crate::custom_view::USER_S_VIEW_BEGIN_RECORD_TYPE
        | crate::custom_view::USER_S_VIEW_END_RECORD_TYPE => {},
        OBJ | 0x0083 | 0x0084 | 0x00a0 | 0x00a1 | 0x00ec | 0x00ed => {},
        // Future record headers, axes, layouts and XML properties.
        0x0850 | 0x0852..=0x0857 | DATA_LAB_EXT | DATA_LAB_EXT_CONTENTS => {},
        0x089c..=0x089e | 0x08a4..=0x08a7 | 0x08c9..=0x08cb => {},
        // Series, geometry, axes and cached data.
        0x1001 | SERIES | DATA_FORMAT | LINE_FORMAT | MARKER_FORMAT | AREA_FORMAT => {},
        PIE_FORMAT | 0x100c | CHART_FORMAT | LEGEND | SERIES_LIST => {},
        BAR | LINE | PIE | AREA | SCATTER | RADAR | SURFACE | RADAR_AREA | BOP_POP => {},
        CRT_LINE | AXIS | TICK | VALUE_RANGE | CAT_SER_RANGE | AXIS_LINE | CRT_LINK => {},
        DEFAULT_TEXT | TEXT | OBJECT_LINK | FRAME | PLOT_AREA | DROP_BAR => {},
        crate::chart_3d::CHART_3D_RECORD_TYPE | AXIS_PARENT | SHT_PROPS | SER_TO_CRT => {},
        AXES_USED | SERIES_PARENT | SERIES_FORMAT | 0x104b | 0x104e | POS => {},
        BRAI | 0x105b | 0x1062 | BAR_SHAPE | PLOT_GROWTH => {},
        0x103c | 0x1063 => {}, // PicF and Dat
        0x0200 | BLANK | NUMBER | 0x0205 | SI_INDEX => {},
        _ => return invalid(kind, "unrecognized chart record"),
    }
    Ok(())
}
