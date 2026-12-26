//! Series collections in an Excel chart. A DataFormat for one point or for
//! the group default must never become the formatting of an entire series.

mod extended;
mod links;
mod style;

use super::{Limits, Location, Range, ranges_with, selected_chart};
use crate::chart::model::Chart;
use crate::chart::wire::{
    AREA_FORMAT, AXIS_PARENT, BEGIN, CHART_FORMAT, DATA_FORMAT, END, LINE_FORMAT, MARKER_FORMAT,
    SER_TO_CRT, SERIES, SERIES_FORMAT, SERIES_PARENT, parse_area_format, parse_line_format, u16_at,
};
use crate::chart::{AreaFormat, LineFormat, Role};
use crate::chart_property_stream::SHAPE_PROPS_STREAM_RECORD_TYPE;
use crate::sheet_features::Area;
use crate::{Color, Error, Package, Result, ShapePropsStream};
use litchi_core::edit::RefusalKind;

const AUX_TREND: u16 = 0x104b;
const GEL_FRAME: u16 = 0x1066;
/// Automatic marker symbols in plot order: diamond, square, triangle, x,
/// star, circle, plus, dot and dash.
const AUTO_MARKERS: [u16; 9] = [2, 1, 3, 4, 5, 8, 9, 6, 7];

/// Formatting and linked data of one BIFF series in record order.
#[derive(Clone, Debug, Default, PartialEq)]
#[non_exhaustive]
pub struct SeriesDetails {
    /// Worksheet formulas indexed by the BIFF data-link role.
    pub references: [Option<String>; 4],
    /// Cached or linked values, indexed by role.
    pub linked: [Vec<crate::chart::Value>; 4],
    /// Line or outline of the whole series.
    pub line: Option<LineFormat>,
    /// Fill of the whole series.
    pub area: Option<AreaFormat>,
    /// A direct solid OfficeArt fill, when present.
    pub fill: Option<[u8; 3]>,
    /// Marker code, size in twips and fill RGB.
    pub marker: Option<(u16, u32, [u8; 3])>,
    /// Whether the marker interior is suppressed.
    pub marker_hidden: bool,
    /// The line, area and marker belong to the chart group, not to the
    /// series. Their automatic colors and sizes are then only placeholders.
    pub inherited: bool,
    /// Excel chooses the marker automatically.
    pub marker_auto: bool,
    /// Smoothing, when a series or group format is available.
    pub smooth: Option<bool>,
    /// The series belongs to the secondary axis group.
    pub secondary: bool,
    /// The series draws a trendline or the error bars of another series.
    pub auxiliary: bool,
    /// Equation and R-squared display flags of the first attached trendline.
    pub trend: Option<(bool, bool)>,
    /// Extended series and marker formatting, respectively.
    pub shapes: [Option<ShapePropsStream>; 2],
    /// A line-only shape stream whose checksum disagrees with LineFormat.
    pub stale_line: bool,
    records: std::ops::Range<usize>,
    format: std::ops::Range<usize>,
    group: Option<u16>,
    plot_order: Option<u16>,
}

/// A chart and its series records, without materializing the linked worksheets.
pub struct SeriesSource {
    package: Package,
    /// Shared pie explosion percentage, excluding mixed point overrides.
    pub explosion: Option<u32>,
    entry: super::Entry,
    range: std::ops::Range<usize>,
}

impl Package {
    /// Read chart summaries and retain the source of each chart's series.
    ///
    /// # Errors
    /// Returns the same errors as [Self::sheet_charts_with_details].
    pub fn sheet_chart_sources(
        &self,
        sheet: usize,
    ) -> crate::package::Result<impl Iterator<Item = (SeriesSource, crate::chart::ChartDetails)> + '_>
    {
        Ok(self
            .read_sheet_charts(sheet, true)?
            .into_iter()
            .map(|mut c| {
                // A query can retain every chart at once. Formatting and label
                // payloads are already available in the shared workbook bytes.
                let chart = &mut c.entry.chart;
                let explosion = super::plot::explosion(chart)
                    .filter(|(_, uniform)| *uniform)
                    .map(|(v, _)| v);
                chart.formatting = Vec::new();
                chart.data_labels = Vec::new();
                chart
                    .unknown_records
                    .retain(|r| r.record_type == crate::chart_3d::CHART_3D_RECORD_TYPE);
                chart.unknown_records.shrink_to_fit();
                (
                    SeriesSource {
                        package: self.clone(),
                        explosion,
                        entry: c.entry,
                        range: c.start..c.end,
                    },
                    c.details,
                )
            }))
    }
}

impl SeriesSource {
    /// The chart summary and its host. For a full inventory including
    /// formatting and opaque records use [Package::sheet_charts].
    #[must_use]
    pub fn entry(&self) -> &super::Entry {
        &self.entry
    }

    /// Resolve the series properties, preferring the chart cache to worksheet data.
    ///
    /// # Errors
    /// Returns an error if the package source changed or cannot be read.
    pub fn series(&self) -> crate::package::Result<Vec<SeriesDetails>> {
        let stream = self.package.workbook_stream()?;
        let input = &stream[self.range.clone()];
        let limits = Limits::default();
        let records = ranges_with(input, limits.max_records_per_chart)
            .map_err(crate::package::Error::Reader)?;
        let mut details = project(input, &records);
        let chart = &self.entry.chart;
        if let Ok(reader) = self.package.reader_ref() {
            links::resolve(reader, chart, &mut details);
        }
        // SIIndex cells are interleaved by row.
        // Use the original slot as a tie breaker. A chart contains at
        // most 32,000 cache cells, so both fields fit in a single key.
        let mut cells: Vec<u32> = chart
            .cached_values
            .iter()
            .enumerate()
            .map(|(i, c)| u32::from(c.point) << 16 | i as u32)
            .collect();
        cells.sort_unstable();
        for key in cells {
            let cell = &chart.cached_values[key as u16 as usize];
            if let Some(d) = details.get_mut(cell.series as usize) {
                d.linked[cell.kind as usize].push(cell.value.clone());
            }
        }
        Ok(details)
    }
}

fn project(input: &[u8], records: &[Range]) -> Vec<SeriesDetails> {
    let mut out: Vec<SeriesDetails> = Vec::new();
    let mut secondary = [false; 10];
    let mut defaults = [None; 10];
    let mut group = None;
    let mut parent = false;
    let mut depth = 0;
    let mut level = None;
    for (i, r) in records.iter().enumerate() {
        let data = &input[r.body_start..r.end];
        match r.kind {
            AXIS_PARENT => parent = data[0] == 1,
            CHART_FORMAT => {
                group = Some((depth + 1, data[18] as usize));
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
                if group.is_some_and(|(level, _)| level == depth) {
                    group = None;
                }
                depth -= 1;
            },
            DATA_FORMAT if data.starts_with(&[0, 0, 0, 0, 0xfd, 0xff]) => {
                if let Some((at, id)) = group
                    && depth == at
                    && let Some(slot) = defaults.get_mut(id)
                {
                    *slot = format_range(records, i);
                }
            },
            _ if level != Some(depth) => (),
            SERIES_PARENT => {
                if let Some(d) = out.last_mut() {
                    d.auxiliary = true;
                }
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
                if let Some(d) = out.last_mut() {
                    d.plot_order = u16_at(data, 4).ok();
                    if let Some((start, end)) = format_range(records, i) {
                        d.format = start..end;
                    }
                }
            },
            _ => (),
        }
    }
    for (index, d) in out.iter_mut().enumerate() {
        // Excel emits an SS containing only Chart3DBarShape when the
        // group's format applies. Never use group offsets for an edit.
        let own = &records[d.format.clone()];
        if !own
            .iter()
            .any(|r| matches!(r.kind, LINE_FORMAT | MARKER_FORMAT | AREA_FORMAT))
            && let Some((start, end)) = d
                .group
                .and_then(|id| defaults.get(usize::from(id)).copied().flatten())
        {
            d.read_format(input, &records[start..end]);
            d.inherited = true;
            // The group stores one symbol, but Excel cycles through the
            // automatic symbols in plot order. A reordered series records
            // its order in DataFormat; without one it follows its position.
            if d.marker_auto
                && let Some((symbol @ 1.., ..)) = &mut d.marker
            {
                let order = d.plot_order.map_or(index, usize::from);
                *symbol = AUTO_MARKERS[order % AUTO_MARKERS.len()];
            }
        }
        d.read_format(input, own);
        if d.line.is_some() || d.marker.is_some() {
            d.smooth.get_or_insert(false);
        }
        d.secondary = d
            .group
            .and_then(|id| secondary.get(usize::from(id)))
            .copied()
            .unwrap_or(false);
    }
    out
}

fn format_range(records: &[Range], index: usize) -> Option<(usize, usize)> {
    if records.get(index + 1)?.kind != BEGIN {
        return None;
    }
    let start = index + 2;
    let end = records[start..].iter().position(|r| r.kind == END)?;
    Some((start, start + end))
}

impl SeriesDetails {
    fn read_format(&mut self, input: &[u8], records: &[Range]) {
        let mut line = None;
        for f in records {
            let v = &input[f.body_start..f.end];
            match f.kind {
                GEL_FRAME => self.fill = gel_fill(v),
                LINE_FORMAT => {
                    self.line = parse_line_format(v).ok();
                    line = Some(v);
                },
                AREA_FORMAT => self.area = parse_area_format(v).ok(),
                MARKER_FORMAT if v.len() == 20 => {
                    self.marker_hidden = v[10] & 0x10 != 0;
                    self.marker_auto = v[10] & 1 != 0;
                    self.marker = Some((
                        u16::from_le_bytes([v[8], v[9]]),
                        u32::from_le_bytes([v[16], v[17], v[18], v[19]]),
                        [v[4], v[5], v[6]],
                    ));
                },
                SERIES_FORMAT => self.smooth = Some(v[0] & 1 != 0),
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
        // Excel ignores stale XML. For an automatic interior with no
        // GelFrame, only LineFormat participates in the stream checksum.
        if let (Some(line), Some(shape)) = (line, &self.shapes[0])
            && self.area.as_ref().is_some_and(|a| a.flags & 1 != 0)
            && !records.iter().any(|r| r.kind == GEL_FRAME)
        {
            self.stale_line = extended::checksum(line) != shape.checksum();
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
    /// Exact series line or fill color, with a palette fallback for extended styles.
    Color(Color),
    /// Line width in English Metric Units (12,700 per point).
    LineWidth(u32),
    /// BIFF line pattern.
    Dash(u16),
}

fn refusal(reason: &'static str) -> Error {
    Error::refused(RefusalKind::UnsupportedTarget, "set chart series", reason)
}

fn unsupported() -> Error {
    refusal("the chart does not have an editable record for this series property")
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
    let input = &stream[stored.start..stored.end];
    let records = ranges_with(input, limits.max_records_per_chart)?;
    let projected = project(input, &records);
    let d = projected.get(index).ok_or_else(unsupported)?;
    if d.records.is_empty() {
        return Err(unsupported());
    }
    let group = chart
        .groups
        .iter()
        .find(|g| Some(g.order) == d.group)
        .ok_or_else(unsupported)?;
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

#[cfg(test)]
mod tests;
