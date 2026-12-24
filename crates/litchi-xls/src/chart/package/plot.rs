//! Plot options stored in the chart group, frames and sheet properties.
pub(in crate::chart) mod blanks;
mod fill;
mod legend;

use super::{Limits, Location, Range, ranges_with, selected_chart};
use crate::chart::wire::{BEGIN, CHART_FORMAT, PIE, PIE_FORMAT, SCATTER};
use crate::chart::{ChartDetails, Format, GroupKind, Kind};
use crate::chart_3d::CHART_3D_RECORD_TYPE;
use crate::{Color, Error, Package, Result};
use litchi_core::edit::RefusalKind;

pub use fill::FrameFill;
pub(in crate::chart) use fill::frame;
pub(in crate::chart) use legend::overlay;

/// A setting of an existing Excel chart.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum PlotChange {
    /// Legend position in BIFF order (bottom, top right, top, right, left).
    Legend(u8),
    /// Whether the legend overlaps the plot.
    LegendOverlay(bool),
    /// Chart frame fill.
    ChartFill(FrameFill),
    /// Plot frame fill.
    PlotFill(FrameFill),
    /// Gap between 3-D series, in percent.
    GapDepth(u16),
    /// Clockwise angle in degrees.
    FirstSliceAngle(u16),
    /// Distance from the pie center, in percent.
    Explosion(u16),
    /// Inner diameter of a doughnut as a percentage of its diameter.
    HoleSize(u16),
    /// Bubble size percentage.
    BubbleScale(u16),
    /// Empty cells displayed as gaps (0), zero (1) or interpolated values (2).
    Blanks(u8),
}

type Patch = (std::ops::Range<usize>, Vec<u8>);

fn refusal(reason: &'static str) -> Error {
    Error::refused(RefusalKind::UnsupportedTarget, "set chart plot", reason)
}

fn unsupported() -> Error {
    refusal("the chart is missing a required BIFF record or contains conflicting records")
}

fn unique(records: &[Range], kind: u16) -> Result<&Range> {
    let mut found = records.iter().filter(|r| r.kind == kind);
    let r = found.next().ok_or_else(unsupported)?;
    if found.next().is_some() {
        return Err(unsupported());
    }
    Ok(r)
}

impl ChartDetails {
    /// Legend position from the extended layout or the classic legend.
    #[must_use]
    pub fn legend_position(&self, legend: &crate::chart::Legend) -> u8 {
        self.legend_layout
            .as_ref()
            .map_or(legend.position, |l| l.auto_layout_type())
    }
}

// A point override alone does not control the other slices.
pub(super) fn explosion(chart: &super::Chart) -> Option<(u32, bool)> {
    if chart.kind() != Kind::Pie || chart.series.len() != 1 {
        return None;
    }
    let mut whole = false;
    let mut default = None;
    let mut uniform = true;
    for format in &chart.formatting {
        match format {
            Format::Data { point, series, .. } => whole = *point == u16::MAX && *series == 0,
            Format::Pie(pie) => {
                let n = pie.explode().get();
                if whole && default.replace(n).is_some() {
                    return None;
                }
                uniform &= default == Some(n) && n <= 400;
            },
            _ => (),
        }
    }
    Some((default?, uniform))
}

pub(crate) fn plot_replacement(
    package: &Package,
    stream: &[u8],
    location: &Location,
    change: PlotChange,
) -> Result<Option<Patch>> {
    use PlotChange::*;
    let limits = Limits::default();
    let stored = selected_chart(stream, location, limits)?;
    let c = &stored.entry.chart;
    let input = &stream[stored.start..stored.end];
    let records = ranges_with(input, limits.max_records_per_chart)?;
    let reader = package.reader_ref().map_err(|_| unsupported())?;
    let word = |at, n: u16| (at..at + 2, n.to_le_bytes().to_vec());
    let (range, bytes) = match change {
        Legend(_) | LegendOverlay(_) => legend::patch(input, &records, c, &stored.details, change)?,
        PlotFill(FrameFill::None) if !c.plot_area_present => return Ok(None),
        ChartFill(v) | PlotFill(v) => fill::patch(
            input,
            &records,
            reader.palette(),
            matches!(change, PlotFill(_)),
            v,
        )?,
        Blanks(n @ 0..=2) => blanks::patch(input, &records, c, n)?,
        _ if c.groups.len() != 1 => return Err(refusal("select a chart with one plot group")),
        GapDepth(n @ 0..=500)
            if c.is_3d() && matches!(c.kind(), Kind::Bar | Kind::Line | Kind::Area) =>
        {
            let r = unique(&records, CHART_3D_RECORD_TYPE)?;
            crate::Chart3d::parse(&input[r.body_start..r.end]).map_err(|_| unsupported())?;
            word(r.body_start + 10, n)
        },
        Explosion(n @ 0..=400) if explosion(c).is_some() => {
            // Excel writes both the series default and point overrides.
            let mut pies = records.iter().filter(|r| r.kind == PIE_FORMAT);
            let first = pies.next().ok_or_else(unsupported)?.body_start;
            let last = pies.next_back().map_or(first, |r| r.body_start);
            let mut bytes = input[first..last + 2].to_vec();
            for r in records.iter().filter(|r| r.kind == PIE_FORMAT) {
                let at = r.body_start - first;
                bytes[at..at + 2].copy_from_slice(&n.to_le_bytes());
            }
            (first..last + 2, bytes)
        },
        GapDepth(_) => {
            return Err(refusal(
                "gap depth requires a 3-D bar, column, line or area chart",
            ));
        },
        Explosion(_) => {
            return Err(refusal(
                "explosion requires a pie or doughnut with a single series and a default slice format",
            ));
        },
        _ => {
            let (kind, offset, n) = match (change, &c.groups[0].kind) {
                (FirstSliceAngle(n @ 0..=360), GroupKind::Pie { .. }) if !c.is_3d() => (PIE, 0, n),
                (HoleSize(n @ 1..=90), GroupKind::Pie { hole_size, .. }) if *hole_size != 0 => {
                    (PIE, 2, n)
                },
                (BubbleScale(n @ 0..=300), GroupKind::Scatter { flags, .. }) if flags & 1 != 0 => {
                    (SCATTER, 0, n)
                },
                (FirstSliceAngle(_), _) => {
                    return Err(refusal(
                        "the first slice angle requires a two-dimensional pie or doughnut chart",
                    ));
                },
                (HoleSize(_), _) => return Err(refusal("hole size requires a doughnut chart")),
                (BubbleScale(_), _) => return Err(refusal("bubble scale requires a bubble chart")),
                _ => return Err(unsupported()),
            };
            let i = records
                .iter()
                .position(|r| r.kind == CHART_FORMAT)
                .ok_or_else(unsupported)?;
            let [_, begin, family, ..] = &records[i..] else {
                return Err(unsupported());
            };
            if begin.kind != BEGIN || family.kind != kind || family.end - family.body_start != 6 {
                return Err(unsupported());
            }
            word(family.body_start + offset, n)
        },
    };
    if input[range.clone()] == bytes {
        return Ok(None);
    }
    if records
        .iter()
        .any(|r| r.kind == 0x12 && input[r.body_start..r.end] != [0, 0])
        || reader
            .sheet(location.sheet_index())
            .and_then(|s| s.parsed_worksheet_index())
            .and_then(|i| reader.xls_worksheet(i).ok())
            .is_some_and(|s| s.protection().objects_protected())
    {
        return Err(refusal(
            "unprotect the chart and worksheet objects before changing the plot",
        ));
    }
    if stream.len() - range.len() + bytes.len() > limits.max_workbook_bytes {
        return Err(refusal(
            "the plot change would exceed the workbook size limit",
        ));
    }
    Ok(Some((
        stored.start + range.start..stored.start + range.end,
        bytes,
    )))
}

#[cfg(test)]
mod tests;
