//! Worksheet charts, their series and axes in binary workbooks.
//!
//! An XLSB worksheet's charts are DrawingML chart parts its drawing's
//! graphic frames name. The paths `/Sheet1/chart[N]`, `/Sheet1/chart[N]/series[K]`
//! and `/Sheet1/chart[N]/axis[@role=ROLE]` use the shared chart projection.
//! Writes are in `feature_write::chart`.

use std::borrow::Cow;
use std::sync::Arc;

use litchi_core::{FileFormat, Position};
use litchi_xlsb as xlsb;
use xlsb::drawing::edit::Placement;

use super::node::{Item, Node, Sheet, SheetHandle};
use super::spec::Kind;
use super::{Xlsb, XlsbOwner};
use crate::error::{Code, Error, Result};
use crate::format::chart::{Role, Summary};
use crate::format::workbook::chart::{Table, anchor_cells, binary_table, binary_value, plot};
use crate::node::spec::{GapSpec, PropSpec};
use crate::node::{PathStep, Value};
use crate::path::navigate::{Lookup, Select};

/// The chart properties. A binary workbook reads the value axis title from
/// the chart and clears the legend and the axis bounds with `null`.
pub(super) static CHART_TABLE: Table = binary_table();

/// A worksheet chart (`/Sheet1/chart[N]`), read from its chart part.
pub(crate) const CHART_PROPS: &[PropSpec] = &CHART_TABLE.props;

/// A chart series (`/Sheet1/chart[N]/series[K]`).
pub(crate) use crate::format::workbook::chart::SERIES_PROPS;

/// A chart axis (`/Sheet1/chart[N]/axis[@role=ROLE]`).
pub(crate) use crate::format::workbook::chart::AXIS_PROPS;

/// A worksheet chart read from its part: the chart's position on the sheet,
/// its anchor's cell geometry and, for a series or axis, the child's
/// position in the summary.
#[derive(Clone)]
pub(crate) struct ChartItem {
    pub(super) chart: u32,
    pub(super) part: Arc<plot::Part>,
    pub(super) cells: Option<[u32; 4]>,
    pub(super) child: u32,
}

impl ChartItem {
    /// The chart part's projection, read on first use.
    pub(super) fn summary(&self) -> Result<&Arc<Summary>> {
        self.part.get()
    }

    pub(super) fn with_child(&self, child: usize) -> Self {
        Self {
            chart: self.chart,
            part: Arc::clone(&self.part),
            cells: self.cells,
            child: u32::try_from(child).unwrap_or(u32::MAX),
        }
    }

    /// The node's last path step.
    pub(super) fn step(&self, kind: Kind) -> PathStep<'static> {
        match kind {
            Kind::Chart => PathStep::at("chart", Position::new(self.chart as usize)),
            Kind::Series => PathStep::at("series", Position::new(self.child as usize)),
            _ => PathStep::at("axis", Position::new(self.child as usize)),
        }
    }

    /// The chart's title, the text a query matches.
    pub(super) fn title(&self) -> Result<Option<Cow<'_, str>>> {
        Ok(self.summary()?.title.as_deref().map(Cow::Borrowed))
    }

    /// The value at `index` of the property table of `kind`.
    pub(super) fn value(&self, kind: Kind, index: usize) -> Option<Value<'_>> {
        let summary = self.summary().ok()?;
        match kind {
            Kind::Chart => binary_value(summary, &self.part, self.cells, index),
            Kind::Series => summary
                .series_value(self.child as usize, SERIES_PROPS.get(index)?.name)
                .or_else(|| {
                    self.part
                        .series(summary.series.get(self.child as usize)?.index, index)
                }),
            _ => {
                let axis = summary.axes.get(self.child as usize)?;
                self.part
                    .axis(axis.id, index)
                    .or_else(|| summary.axis_value(axis, index))
            },
        }
    }
}

/// The property table of a chart element kind.
pub(super) fn props(kind: Kind) -> &'static [PropSpec] {
    match kind {
        Kind::Chart => CHART_PROPS,
        Kind::Series => SERIES_PROPS,
        _ => AXIS_PROPS,
    }
}

/// OfficeCLI's cell geometry of a two-cell anchor: `[x, y, width, height]`.
fn cells(placement: Option<Placement>) -> Option<[u32; 4]> {
    match placement? {
        Placement::TwoCell { from, to } => {
            let mut anchor = xlsb::builder::chart::Anchor::new(from.col, from.row, to.col, to.row);
            (anchor.to_col_offset, anchor.to_row_offset) = (to.col_offset, to.row_offset);
            Some(anchor_cells(&anchor))
        },
        _ => None,
    }
}

fn lost_owner() -> Error {
    Error::new(
        Code::InternalError,
        "an XLSB worksheet handle lost its owner state",
    )
    .with_format(FileFormat::Xlsb)
}

impl SheetHandle {
    /// The worksheet's charts, in drawing order.
    pub(super) fn charts(&self) -> Result<Vec<xlsb::drawing::edit::ChartPart>> {
        if !self.is_grid() {
            return Ok(Vec::new());
        }
        Ok(match self {
            Self::Eager { file, .. } => match &file.0.owner {
                XlsbOwner::Eager(package) => {
                    super::projection(package)?.drawing_charts(self.position().get())?
                },
                XlsbOwner::Source(_) => return Err(lost_owner()),
            },
            Self::Source { sheet, .. } => sheet.drawing_charts()?,
        })
    }

    fn drawing_links(&self) -> Result<xlsb::drawing::DrawingLinks> {
        if !self.is_grid() {
            return Ok(Default::default());
        }
        Ok(match self {
            Self::Eager { file, .. } => match &file.0.owner {
                XlsbOwner::Eager(package) => {
                    super::projection(package)?.drawing_links(self.position().get())?
                },
                XlsbOwner::Source(_) => return Err(lost_owner()),
            },
            Self::Source { sheet, .. } => sheet.drawing_links()?,
        })
    }
}

impl Node<'_> {
    /// Drawing links a dump of this worksheet leaves out.
    pub(crate) fn dump_drawing_links(&self) -> xlsb::drawing::DrawingLinks {
        match self.item() {
            Item::Sheet(sheet) => sheet.handle.drawing_links().unwrap_or_default(),
            _ => Default::default(),
        }
    }
}

/// The charts of a worksheet, in drawing order.
pub(super) fn list(sheet: &Sheet) -> Result<Vec<ChartItem>> {
    Ok(sheet
        .handle
        .charts()?
        .into_iter()
        .enumerate()
        .map(|(index, part)| item(index, part.placement, part.xml))
        .collect())
}

/// The chart at `index` of its worksheet.
pub(super) fn item(index: usize, placement: Option<Placement>, xml: Vec<u8>) -> ChartItem {
    ChartItem {
        chart: u32::try_from(index).unwrap_or(u32::MAX),
        cells: cells(placement),
        part: Arc::new(plot::Part::new(xml, |xml| {
            xlsb::drawing::edit::plot_properties(xml).ok()
        })),
        child: 0,
    }
}

/// Resolve a chart step under a worksheet.
pub(super) fn lookup<'f>(
    file: &'f Xlsb,
    sheet: &Sheet,
    select: Select<'_>,
) -> Result<Lookup<Node<'f>, GapSpec>> {
    let index = match select {
        Select::Ordinal(position) => Some(position.get()),
        Select::None => Some(0),
        Select::Last => None,
        _ => return Ok(Lookup::NotApplicable),
    };
    let mut charts = list(sheet)?;
    let index = index.or_else(|| charts.len().checked_sub(1));
    Ok(match index.filter(|index| *index < charts.len()) {
        Some(index) => Lookup::Found(Node::new_chart(
            file,
            sheet.position,
            Kind::Chart,
            charts.swap_remove(index),
        )),
        None => Lookup::Missing,
    })
}

/// A worksheet chart's series (by position) or axis (by position or
/// `@role`).
pub(super) fn child<'f>(
    file: &'f Xlsb,
    parent: &Node<'f>,
    chart: &ChartItem,
    kind: Kind,
    select: Select<'_>,
) -> Result<Lookup<Node<'f>, GapSpec>> {
    let summary = chart.summary()?;
    let count = if kind == Kind::Series {
        summary.series.len()
    } else {
        summary.axes.len()
    };
    let index = match select {
        Select::Ordinal(ordinal) => Some(ordinal.get()),
        Select::None => Some(0),
        Select::Last => count.checked_sub(1),
        Select::Identity(identities) if kind == Kind::Axis => {
            let mut found = None;
            for (identity, value) in identities.iter() {
                if !identity.key.eq_ignore_ascii_case("role") {
                    return Ok(Lookup::NotApplicable);
                }
                found = Role::parse(value)
                    .and_then(|role| summary.axes.iter().position(|axis| axis.role == role));
            }
            found
        },
        _ => return Ok(Lookup::NotApplicable),
    };
    Ok(match index.filter(|index| *index < count) {
        Some(index) => Lookup::Found(Node::new_chart(
            file,
            parent.sheet_position(),
            kind,
            chart.with_child(index),
        )),
        None => Lookup::Missing,
    })
}

/// A chart's series and axes, as wanted.
pub(super) fn parts(chart: &ChartItem, series: bool, axes: bool) -> Result<Vec<(Kind, ChartItem)>> {
    let summary = chart.summary()?;
    let mut items = Vec::new();
    if series {
        items
            .extend((0..summary.series.len()).map(|index| (Kind::Series, chart.with_child(index))));
    }
    if axes {
        items.extend((0..summary.axes.len()).map(|index| (Kind::Axis, chart.with_child(index))));
    }
    Ok(items)
}

impl<'f> Node<'f> {
    /// A worksheet chart, or one of its series or axes.
    pub(super) fn new_chart(file: &'f Xlsb, sheet: usize, kind: Kind, item: ChartItem) -> Self {
        let item = match kind {
            Kind::Chart => Item::Chart(Box::new(item)),
            Kind::Series => Item::Series(Box::new(item)),
            _ => Item::Axis(Box::new(item)),
        };
        Self::in_sheet_item(file, sheet, item)
    }
}
