//! Series collections in an Excel chart. A DataFormat for one point or for
//! the group default must never become the formatting of an entire series.

mod extended;
pub(super) mod links;
mod style;

use super::{Limits, Location, Range, ranges_with, selected_chart};
use crate::chart::wire::{
    AREA_FORMAT, AXIS_PARENT, BEGIN, CHART_FORMAT, DATA_FORMAT, END, LINE_FORMAT, MARKER_FORMAT,
    SER_TO_CRT, SERIES, SERIES_FORMAT, SERIES_PARENT, parse_area_format, parse_line_format, u16_at,
};
use crate::chart::model::Chart;
use crate::chart::{AreaFormat, LineFormat, Role};
use crate::chart_property_stream::SHAPE_PROPS_STREAM_RECORD_TYPE;
use crate::sheet_features::Area;
use crate::{Color, Error, Package, Result, ShapePropsStream};
use litchi_core::edit::RefusalKind;

const AUX_TREND: u16 = 0x104b;
const GEL_FRAME: u16 = 0x1066;

/// Formatting and linked data of one BIFF series in record order.
#[derive(Clone, Debug, Default, PartialEq)]
#[non_exhaustive]
pub struct SeriesDetails {
    /// Worksheet formulas indexed by the BIFF data-link role.
    pub references: [Option<String>; 4],
    /// Worksheet data for links without a chart cache, indexed by role.
    pub linked: [Vec<crate::chart::Value>; 4],
    /// Line or outline of the whole series.
    pub line: Option<LineFormat>,
    /// Fill of the whole series.
    pub area: Option<AreaFormat>,
    /// A direct solid OfficeArt fill, when present.
    pub fill: Option<[u8; 3]>,
    /// Marker code, size in twips and fill RGB.
    pub marker: Option<(u16, u32, [u8; 3])>,
    /// Smooth the line between points.
    pub smooth: bool,
    /// The series belongs to the secondary axis group.
    pub secondary: bool,
    /// Equation and R-squared display flags of the first attached trendline.
    pub trend: Option<(bool, bool)>,
    /// Extended series and marker formatting, respectively.
    pub shapes: [Option<ShapePropsStream>; 2],
    records: std::ops::Range<usize>,
    format: std::ops::Range<usize>,
    group: Option<u16>,
}

pub(in crate::chart) fn project(input: &[u8], records: &[Range]) -> Vec<SeriesDetails> {
    let mut out: Vec<SeriesDetails> = Vec::new();
    let mut secondary = [false; 10];
    let mut parent = false;
    let mut depth = 0;
    let mut level = None;
    for (i, r) in records.iter().enumerate() {
        let data = &input[r.body_start..r.end];
        match r.kind {
            AXIS_PARENT => parent = data[0] == 1,
            CHART_FORMAT => {
                if let Some(slot) = secondary.get_mut(data[18] as usize) {
                    *slot = parent;
                }
            },
            SERIES => {
                level = Some(depth + 1);
                out.push(SeriesDetails {
                    records: i..i,
                    ..Default::default()
                });
            },
            BEGIN => depth += 1,
            END => {
                if level == Some(depth) {
                    if let Some(d) = out.last_mut() {
                        d.records.end = i;
                    }
                    level = None;
                }
                depth -= 1;
            },
            _ if level != Some(depth) => (),
            SERIES_PARENT => {
                let index = usize::from(data[0]).wrapping_sub(1);
                if let Some(p) = out.get_mut(index)
                    && let Some(t) = records.get(i + 1)
                    && t.kind == AUX_TREND
                    && t.end - t.body_start == 28
                {
                    let flags = &input[t.body_start + 10..t.body_start + 12];
                    p.trend.get_or_insert((flags[0] != 0, flags[1] != 0));
                }
            },
            SER_TO_CRT => {
                if let Some(d) = out.last_mut() {
                    d.group = u16_at(data, 0).ok();
                }
            },
            DATA_FORMAT
                if data.starts_with(&[255, 255])
                    && u16_at(data, 2).ok().map(usize::from) == out.len().checked_sub(1) =>
            {
                if let Some(d) = out.last_mut()
                    && records.get(i + 1).is_some_and(|r| r.kind == BEGIN)
                    && let Some(n) = records[i + 2..].iter().position(|r| r.kind == END)
                {
                    d.format = i + 2..i + 2 + n;
                    d.read_format(input, &records[d.format.clone()]);
                }
            },
            _ => (),
        }
    }
    for d in &mut out {
        d.secondary = d
            .group
            .and_then(|id| secondary.get(usize::from(id)))
            .copied()
            .unwrap_or(false);
    }
    out
}

impl SeriesDetails {
    fn read_format(&mut self, input: &[u8], records: &[Range]) {
        for f in records {
            let v = &input[f.body_start..f.end];
            match f.kind {
                GEL_FRAME => self.fill = gel_fill(v),
                LINE_FORMAT => self.line = parse_line_format(v).ok(),
                AREA_FORMAT => self.area = parse_area_format(v).ok(),
                MARKER_FORMAT if v.len() == 20 => {
                    self.marker = Some((
                        u16::from_le_bytes([v[8], v[9]]),
                        u32::from_le_bytes([v[16], v[17], v[18], v[19]]),
                        [v[4], v[5], v[6]],
                    ));
                },
                SERIES_FORMAT => self.smooth = v[0] & 1 != 0,
                SHAPE_PROPS_STREAM_RECORD_TYPE => {
                    if let Ok(s) = ShapePropsStream::parse(v)
                        && let Some(slot) = self.shapes.get_mut(usize::from(s.object_context()))
                    {
                        *slot = Some(s);
                    }
                },
                _ => (),
            }
        }
    }
}

/// A targeted change to a series of an existing two-dimensional Excel chart.
#[derive(Clone, Copy, Debug)]
#[non_exhaustive]
pub enum SeriesChange<'a> {
    /// Literal caption replacing the series name or its cell link.
    Name(&'a str),
    /// An equal-length worksheet range for values or categories.
    Range(Role, Option<&'a str>, Area),
    /// Enable smoothed line segments.
    Smooth(bool),
    /// Invert the fill for negative points.
    Invert(bool),
    /// BIFF marker symbol.
    Marker(u16),
    /// Marker size in points.
    MarkerSize(u16),
    /// Marker fill from the workbook palette.
    MarkerColor(Color),
    /// Series line or fill from the workbook palette.
    Color(Color),
    /// Line width in English Metric Units (12,700 per point).
    LineWidth(u32),
    /// BIFF line pattern.
    Dash(u16),
}

fn unsupported() -> Error {
    Error::refused(
        RefusalKind::UnsupportedTarget,
        "set chart series",
        "the series, source range or formatting cannot be changed losslessly",
    )
}

type Patch = (std::ops::Range<usize>, Vec<u8>);

pub(crate) fn series_replacement(
    package: &Package,
    stream: &[u8],
    location: &Location,
    index: usize,
    change: SeriesChange<'_>,
) -> Result<Option<Patch>> {
    let limits = Limits::default();
    let stored = selected_chart(stream, location, limits)?;
    let chart = &stored.entry.chart;
    let d = stored.details.series.get(index).ok_or_else(unsupported)?;
    if d.records.is_empty() {
        return Err(unsupported());
    }
    let group = chart
        .groups
        .iter()
        .find(|g| Some(g.order) == d.group)
        .ok_or_else(unsupported)?;
    let input = &stream[stored.start..stored.end];
    let records = ranges_with(input, limits.max_records_per_chart)?;
    let reader = package.reader_ref().map_err(|_| unsupported())?;
    let (range, bytes) = match change {
        SeriesChange::Name(_) | SeriesChange::Range(..) => {
            links::patch(reader, input, &records, chart, index, d, change)?
        },
        _ => style::patch(
            reader.palette(),
            input,
            &records[d.format.clone()],
            &group.kind,
            d,
            change,
        )?,
    };
    if input[range.clone()] == bytes {
        return Ok(None);
    }
    if chart.is_3d()
        || records
            .iter()
            .any(|r| r.kind == 0x12 && input[r.body_start..r.end] != [0, 0])
        || reader
            .sheet(location.sheet_index())
            .and_then(|s| s.parsed_worksheet_index())
            .and_then(|i| reader.xls_worksheet(i).ok())
            .is_some_and(|s| s.protection().objects_protected())
        || stream.len() - range.len() + bytes.len() > limits.max_workbook_bytes
    {
        return Err(unsupported());
    }
    Ok(Some((
        stored.start + range.start..stored.start + range.end,
        bytes,
    )))
}

fn gel_fill(data: &[u8]) -> Option<[u8; 3]> {
    use litchi_odraw::{
        Limits as ArtLimits, Record,
        prop::{Id, Props},
    };
    let limits = ArtLimits::default();
    let (opt, _) = Record::parse(data, 0, limits).ok()?;
    let props = Props::parse(&opt, limits).ok()?;
    if props.get_int(Id::FillType).unwrap_or(0) != 0 {
        return None;
    }
    let color = props.get_color(Id::FillColor)?;
    // Excel can include a palette RGB fallback (fPaletteRGB).
    let [r, g, b, flags] = color.raw().to_le_bytes();
    matches!(flags, 0 | 2).then_some([r, g, b])
}
