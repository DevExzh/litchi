//! Chart formatting shared with a standalone Microsoft Graph substream.

use super::{Limits, Property, ValueAxisChange, property, scale};
use crate::Result;
use crate::chart::wire::{BOF, graph_error, invalid};
use crate::chart::{ChartDetails, codec, model::Chart};
use litchi_ograph::chart::{Plot, Ref};

/// Formatting and datasheet of a Microsoft Graph chart.
#[derive(Debug)]
pub struct Graph {
    /// Chart groups, axes and formatting. Data links belong to the plot.
    pub chart: Chart,
    /// Axis captions and category ranges.
    pub details: ChartDetails,
    /// Graph datasheet and its series links.
    pub plot: Plot,
}

impl Graph {
    /// Read one standalone Graph chart, leaving the surrounding workbook opaque.
    ///
    /// # Errors
    /// Returns an error for an Excel chart or invalid plot or format records.
    pub fn read(input: Ref<'_>) -> Result<Self> {
        let plot = input.graph_plot().map_err(|e| graph_error(BOF, e))?;
        let mut details = ChartDetails::default();
        let chart = codec::parse_formats(
            input.as_bytes(),
            Limits::default(),
            Some(&mut details),
            input.offset(),
            &mut Default::default(),
            true,
        )?;
        if chart.series.len() != plot.series.len() || chart.groups.len() != plot.families.len() {
            return invalid(BOF, "ambiguous Graph chart groups or series");
        }
        Ok(Self {
            chart,
            details,
            plot,
        })
    }

    /// Apply distinct formatting changes to one Graph chart substream.
    /// The caller retains the workbook globals and the OLE preview.
    ///
    /// # Errors
    /// Returns an error for unsupported charts, invalid settings or missing axes.
    pub fn edit(
        input: Ref<'_>,
        properties: &[Property<'_>],
        change: ValueAxisChange,
    ) -> Result<Vec<u8>> {
        let graph = Self::read(input)?;
        let mut bytes = input.as_bytes().to_vec();
        if change != ValueAxisChange::default() {
            let (at, value) = scale::for_chart(&bytes, &graph.chart, change)?;
            bytes[at..at + value.len()].copy_from_slice(&value);
        }
        // Axis titles can also be removed. Both forms own the same label.
        let key = |p: &Property<'_>| match *p {
            Property::Title(_) => 0,
            Property::GapWidth(_) => 1,
            Property::Overlap(_) => 2,
            Property::VaryColors(_) => 3,
            Property::AxisTitle(a, _) | Property::RemoveAxisTitle(a) => 4 + a as u8,
            Property::Reversed(a, _) => 7 + a as u8,
            Property::MajorGridlines(a, _) => 10 + a as u8,
            Property::MinorGridlines(a, _) => 13 + a as u8,
        };
        let mut seen = 0u16;
        for &property in properties {
            let bit = 1 << key(&property);
            if seen & bit != 0 {
                return invalid(BOF, "duplicate Graph chart setting");
            }
            seen |= bit;
            if let Some((range, data)) =
                property::for_chart(&bytes, &graph.chart, &graph.details, property)?
            {
                bytes.splice(range, data);
            }
        }
        let updated = Ref::open(&bytes, input.limits()).map_err(|e| graph_error(BOF, e))?;
        Self::read(updated)?;
        Ok(bytes)
    }
}
