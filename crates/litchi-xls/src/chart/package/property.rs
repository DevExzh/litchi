//! Targeted edits of CHARTFORMATS records in an existing chart.

use super::{Limits, Location, Range, ranges_with, selected_chart, title};
use crate::chart::wire::{
    AREA_FORMAT, AXIS, AXIS_LINE, BAR, BEGIN, CAT_SER_RANGE, CHART_FORMAT, END, FONT_X,
    LINE_FORMAT, TICK, VALUE_RANGE, record, u16_at,
};
use crate::chart::{AxisKind, AxisLineKind, Kind};
use crate::chart_property_stream::{SHAPE_PROPS_STREAM_RECORD_TYPE, TEXT_PROPS_STREAM_RECORD_TYPE};
use crate::{Error, Result};
use litchi_core::edit::RefusalKind;

/// A change to a single existing chart or one unambiguous axis.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum Property<'a> {
    /// Plain literal chart title.
    Title(&'a str),
    /// Plain literal title of the specified axis.
    AxisTitle(AxisKind, &'a str),
    /// Remove a plain literal axis title and its attached label.
    RemoveAxisTitle(AxisKind),
    /// Space between bar clusters as a percentage of bar width (0 to 500).
    GapWidth(u16),
    /// Series overlap in percent (−100 to 100). Positive values overlap.
    Overlap(i16),
    /// Vary the point colors of a single series.
    VaryColors(bool),
    /// Reverse the order of an axis.
    Reversed(AxisKind, bool),
    /// Show or hide major gridlines.
    MajorGridlines(AxisKind, bool),
    /// Show or hide minor gridlines.
    MinorGridlines(AxisKind, bool),
}

fn unsupported() -> Error {
    Error::refused(
        RefusalKind::UnsupportedTarget,
        "set chart property",
        "select a single compatible chart group or axis with unambiguous BIFF records",
    )
}

type Replacement = (std::ops::Range<usize>, Vec<u8>);

pub(crate) fn replacement(
    stream: &[u8],
    location: &Location,
    property: Property<'_>,
) -> Result<Option<Replacement>> {
    let limits = Limits::default();
    let chart = selected_chart(stream, location, limits)?;
    let patch = for_chart(
        &stream[chart.start..chart.end],
        &chart.entry.chart,
        &chart.details,
        property,
    )?;
    let Some((range, bytes)) = patch else {
        return Ok(None);
    };
    let range = chart.start + range.start..chart.start + range.end;
    let len = stream.len() - range.len() + bytes.len();
    if len > limits.max_workbook_bytes {
        return Err(Error::Limit {
            kind: crate::LimitKind::StreamBytes,
            observed: len as u64,
            maximum: limits.max_workbook_bytes as u64,
        });
    }
    Ok(Some((range, bytes)))
}

pub(super) fn for_chart(
    input: &[u8],
    c: &crate::chart::model::Chart,
    details: &crate::chart::ChartDetails,
    property: Property<'_>,
) -> Result<Option<Replacement>> {
    use Property::*;
    let limits = Limits::default();
    let records = ranges_with(input, limits.max_records_per_chart)?;
    let body = |r: &Range| &input[r.body_start..r.end];
    let word = |at, value: u16| (at..at + 2, value.to_le_bytes().to_vec());
    let flag = |at, mask: u16, on| {
        let bits = u16_at(input, at)?;
        Ok::<_, Error>(word(at, if on { bits | mask } else { bits & !mask }))
    };
    let (range, bytes) = match property {
        Title(text) => title::replacement(input, &records, c.title.as_deref(), 1, Some(text))?,
        AxisTitle(kind, _) | RemoveAxisTitle(kind) => {
            if c.axes.iter().filter(|a| a.kind == kind).count() != 1 {
                return Err(unsupported());
            }
            let link = match kind {
                AxisKind::CategoryOrHorizontal => 3,
                AxisKind::ValueOrVertical => 2,
                AxisKind::Series => 7,
            };
            title::replacement(
                input,
                &records,
                details.axis_title(kind),
                link,
                match property {
                    AxisTitle(_, text) => Some(text),
                    _ => None,
                },
            )?
        },
        GapWidth(_) | Overlap(_) | VaryColors(_) => {
            let i = records
                .iter()
                .position(|r| r.kind == CHART_FORMAT)
                .ok_or_else(unsupported)?;
            let [format, begin, family, ..] = &records[i..] else {
                return Err(unsupported());
            };
            if c.groups.len() != 1 || begin.kind != BEGIN || body(format).len() != 20 {
                return Err(unsupported());
            }
            if let VaryColors(on) = property {
                // [MS-XLS] 2.4.48 ignores fVaried for these groups.
                if c.series.len() != 1
                    || matches!(c.kind(), Kind::Area | Kind::Stock | Kind::Surface)
                {
                    return Err(unsupported());
                }
                flag(format.body_start + 16, 1, on)?
            } else {
                if family.kind != BAR || body(family).len() != 6 {
                    return Err(unsupported());
                }
                match property {
                    GapWidth(n @ 0..=500) => word(family.body_start + 2, n),
                    Overlap(_) if c.is_3d() => {
                        return Err(Error::refused(
                            RefusalKind::UnsupportedTarget,
                            "set chart overlap",
                            "overlap requires a two-dimensional bar or column chart",
                        ));
                    },
                    // Excel stores separation in Bar.pcOverlap, with the opposite sign to DrawingML.
                    Overlap(n @ -100..=100) => word(family.body_start, (-n) as u16),
                    _ => {
                        return Err(Error::refused(
                            RefusalKind::InvalidValue,
                            "set chart property",
                            "use gapWidth from 0 to 500 and overlap from -100 to 100",
                        ));
                    },
                }
            }
        },
        Reversed(kind, _) | MajorGridlines(kind, _) | MinorGridlines(kind, _) => {
            let mut axes = c.axes.iter().enumerate().filter(|(_, a)| a.kind == kind);
            let (index, axis) = axes.next().ok_or_else(unsupported)?;
            let (i, _) = records
                .iter()
                .enumerate()
                .filter(|(_, r)| r.kind == AXIS)
                .nth(index)
                .ok_or_else(unsupported)?;
            if axes.next().is_some() || records.get(i + 1).is_none_or(|r| r.kind != BEGIN) {
                return Err(unsupported());
            }
            let rest = &records[i + 2..];
            if let Reversed(_, on) = property {
                let r = rest.first().ok_or_else(unsupported)?;
                match (r.kind, body(r).len()) {
                    (VALUE_RANGE, 42) => flag(r.body_start + 40, 0x40, on)?,
                    (CAT_SER_RANGE, 8) => flag(r.body_start + 6, 4, on)?,
                    _ => return Err(unsupported()),
                }
            } else {
                let (id, line, on) = match property {
                    MajorGridlines(_, on) => (1, AxisLineKind::MajorGridlines, on),
                    MinorGridlines(_, on) => (2, AxisLineKind::MinorGridlines, on),
                    _ => return Err(unsupported()),
                };
                if axis.has_visible_line(line) == on {
                    return Ok(None);
                }
                gridlines(input, rest, id, on)?
            }
        },
    };
    Ok((input[range.clone()] != bytes).then_some((range, bytes)))
}

// The classic AXS production has ordered AxisLine/LineFormat pairs. Extended
// line styling can duplicate a gridline, so only splice a plain collection.
fn gridlines(input: &[u8], records: &[Range], id: u16, on: bool) -> Result<Replacement> {
    let end = records
        .iter()
        .position(|r| r.kind == END)
        .ok_or_else(unsupported)?;
    let mut at = records[end].start;
    if records[..end].iter().any(|r| {
        matches!(
            r.kind,
            SHAPE_PROPS_STREAM_RECORD_TYPE | TEXT_PROPS_STREAM_RECORD_TYPE
        )
    }) {
        return Err(Error::refused(
            RefusalKind::UnsupportedContent,
            "set chart gridlines",
            "changing gridlines would conflict with extended line formatting from Excel 2007 or later",
        ));
    }
    let mut found = None;
    let mut last = None;
    for (i, r) in records[..end].iter().enumerate() {
        match r.kind {
            AXIS_LINE => {
                let role = u16_at(input, r.body_start)?;
                let line = records
                    .get(i + 1)
                    .filter(|r| r.kind == LINE_FORMAT)
                    .ok_or_else(unsupported)?;
                if last.is_some_and(|v| role <= v) {
                    return Err(unsupported());
                }
                last = Some(role);
                if role == id {
                    found = Some(r.start..line.end);
                } else if role > id {
                    at = at.min(r.start);
                }
            },
            AREA_FORMAT => at = at.min(r.start),
            // ValueRange, CatSerRange, AxcExt, IFmtRecord, Tick and FontX precede the pairs.
            VALUE_RANGE | CAT_SER_RANGE | 0x1062 | 0x104e | TICK | FONT_X | LINE_FORMAT => {},
            _ => return Err(unsupported()),
        }
    }
    if !on {
        return Ok((found.ok_or_else(unsupported)?, Vec::new()));
    }
    // Automatic solid hairline with the chart foreground color.
    let mut bytes = record(AXIS_LINE, &id.to_le_bytes())?;
    bytes.extend(record(
        LINE_FORMAT,
        &[0, 0, 0, 0, 0, 0, 255, 255, 9, 0, 77, 0],
    )?);
    Ok((found.unwrap_or(at..at), bytes))
}
