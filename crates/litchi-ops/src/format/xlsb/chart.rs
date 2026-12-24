//! Worksheet charts, their series and axes in binary workbooks.
//!
//! An XLSB worksheet's charts are DrawingML chart parts its drawing's
//! graphic frames name. The paths `/Sheet1/chart[N]`, `/Sheet1/chart[N]/series[K]`
//! and `/Sheet1/chart[N]/axis[@role=ROLE]` use the shared chart projection.
//! Changes to existing charts, series and axes go through the worksheet
//! drawing transaction.

use std::borrow::Cow;
use std::sync::Arc;

use litchi_core::{FileFormat, Position};
use litchi_xlsb as xlsb;
use xlsb::drawing::edit::Placement;

use super::node::{Item, Node, Sheet, SheetHandle};
use super::spec::Kind;
use super::{Xlsb, XlsbOwner};
use crate::error::{Code, Error, Result};
use crate::format::chart::{self as shared, Role, Summary};
use crate::format::workbook::chart::plot;
use crate::node::spec::{GapSpec, PropSpec};
use crate::node::{PathStep, Value};
use crate::path::navigate::{Lookup, Select};
use crate::value::ValueType;

/// A worksheet chart's readable keys, by index.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum ChartKey {
    ChartType,
    Title,
    Legend,
    Categories,
    CatTitle,
    AxisTitle,
    AxisMin,
    AxisMax,
    MajorUnit,
    SeriesCount,
    X,
    Y,
    Width,
    Height,
}

const CHART_KEYS: [ChartKey; 14] = [
    ChartKey::ChartType,
    ChartKey::Title,
    ChartKey::Legend,
    ChartKey::Categories,
    ChartKey::CatTitle,
    ChartKey::SeriesCount,
    ChartKey::X,
    ChartKey::Y,
    ChartKey::Width,
    ChartKey::Height,
    ChartKey::AxisTitle,
    ChartKey::AxisMin,
    ChartKey::AxisMax,
    ChartKey::MajorUnit,
];

/// A worksheet chart (`/Sheet1/chart[N]`), read from its chart part.
const fn writable(name: &'static str, ty: ValueType) -> PropSpec {
    let mut p = PropSpec::new(name, ty);
    p.access.set = true;
    p.admission.clear = true;
    p
}

const BASE: &[PropSpec] = &[
    PropSpec::new("chartType", ValueType::Text),
    writable("title", ValueType::Text),
    writable("legend", ValueType::Text),
    PropSpec::new("categories", ValueType::Text),
    writable("catTitle", ValueType::Text),
    PropSpec::new("seriesCount", ValueType::Int),
    PropSpec::new("x", ValueType::Int),
    PropSpec::new("y", ValueType::Int),
    PropSpec::new("width", ValueType::Int),
    PropSpec::new("height", ValueType::Int),
    writable("axisTitle", ValueType::Text),
    writable("axisMin", ValueType::Number),
    writable("axisMax", ValueType::Number),
    {
        let mut v = writable("majorUnit", ValueType::Number);
        v.admission.clear = false;
        v
    },
];

const _: () = assert!(CHART_KEYS.len() == BASE.len());
pub(crate) const CHART_PROPS: &[PropSpec] = &{
    let mut props = [BASE[0]; BASE.len() + shared::EXTRA_COUNT];
    let mut i = 0;
    while i < BASE.len() {
        props[i] = BASE[i];
        i += 1;
    }
    while i < props.len() {
        let mut spec = shared::extra(i - BASE.len()).1;
        spec.access.set = true;
        props[i] = spec;
        i += 1;
    }
    props
};

/// Resolve chart-wide settings once, including both kinds of plot formatting.
pub(super) fn assign(
    changes: &mut shared::ChartEdit,
    summary: &Summary,
    props: &crate::Props<'_>,
) -> Result<()> {
    use crate::value::Scalar;
    const ORDER: [usize; CHART_PROPS.len()] = shared::axis::order(CHART_PROPS);
    let mut seen = shared::Assigned::default();
    for (key, value) in props.iter() {
        let i = shared::axis::lookup(CHART_PROPS, &ORDER, key.as_str())
            .or_else(|| shared::extra_alias(key.as_str()).map(|i| BASE.len() + i))
            .filter(|i| CHART_PROPS[*i].access.set)
            .ok_or_else(|| {
                Error::new(Code::UnsupportedProperty, "unsupported chart property")
                    .with_property_wire(key.as_str().to_owned())
            })?;
        let spec = CHART_PROPS[i];
        if !seen.insert(i) {
            return Err(
                Error::new(Code::InvalidArgument, "duplicate chart property")
                    .with_property_wire(spec.name),
            );
        }
        if value.is_null() && !spec.admission.clear {
            return Err(
                Error::new(Code::InvalidValue, "the property cannot be cleared")
                    .with_property_wire(spec.name),
            );
        }
        value
            .with_coerced(shared::axis::input_type(spec), |v| {
                let label = || match v {
                    Some(Scalar::Text(t)) => Some(t.to_owned()),
                    _ => None,
                };
                let axis = |role| {
                    let mut axes = summary.axes.iter().filter(|a| a.role == role);
                    axes.next()
                        .filter(|a| {
                            axes.next().is_none()
                                && summary.axes.iter().filter(|b| b.id == a.id).count() == 1
                        })
                        .ok_or_else(|| {
                            Error::new(
                                Code::UnsupportedCapability,
                                "the chart needs one unambiguous axis of the selected role",
                            )
                        })
                };
                match CHART_KEYS.get(i) {
                    Some(ChartKey::Title) => changes.title = Some(label()),
                    Some(ChartKey::Legend) => {
                        changes.legend = Some(shared::parse_legend(&label().unwrap_or_default())?)
                    },
                    Some(ChartKey::CatTitle | ChartKey::AxisTitle) => {
                        let a = axis(if CHART_KEYS[i] == ChartKey::CatTitle {
                            Role::Category
                        } else {
                            Role::Value
                        })?;
                        let next = label();
                        if next.as_ref().is_some_and(|t| {
                            t.is_empty()
                                || t.chars()
                                    .any(|c| c.is_control() || matches!(c, '\u{fffe}' | '\u{ffff}'))
                        }) {
                            return Err(Error::new(
                                Code::InvalidValue,
                                "expected non-empty label text",
                            ));
                        }
                        if a.title != next {
                            changes.axis_titles.push((a.id, next));
                        }
                    },
                    Some(ChartKey::AxisMin | ChartKey::AxisMax | ChartKey::MajorUnit) => {
                        let key = match CHART_KEYS[i] {
                            ChartKey::AxisMin => "min",
                            ChartKey::AxisMax => "max",
                            _ => "majorUnit",
                        };
                        changes.set_axis(axis(Role::Value)?, key, v)?;
                    },
                    None => {
                        changes.format(summary, shared::extra(i - BASE.len()).0, spec.name, v)?
                    },
                    _ => {
                        return Err(Error::new(
                            Code::UnsupportedProperty,
                            "unsupported chart property",
                        ));
                    },
                }
                Ok(())
            })
            .map_err(|e| e.with_property_wire(spec.name))?;
    }
    if changes
        .axis_ranges
        .iter()
        .any(|(_, lo, hi)| lo.zip(*hi).is_some_and(|(l, h)| l >= h))
    {
        return Err(Error::new(
            Code::InvalidValue,
            "the axis minimum must be below the maximum",
        )
        .with_property_wire("axisMin"));
    }
    Ok(())
}

/// A chart series (`/Sheet1/chart[N]/series[K]`).
pub(crate) const SERIES_PROPS: &[PropSpec] = &{
    let mut props = *shared::SERIES_PROPS;
    let mut i = 0;
    while i < props.len() {
        props[i].access.add = false;
        i += 1;
    }
    props
};

/// A chart axis (`/Sheet1/chart[N]/axis[@role=ROLE]`).
pub(crate) use shared::axis::PROPS as AXIS_PROPS;

/// A worksheet chart read from its part: the chart's position on the sheet,
/// its anchor's cell geometry and, for a series or axis, the child's
/// position in the summary.
#[derive(Clone)]
pub(crate) struct ChartItem {
    pub(super) chart: u32,
    pub(super) part: Arc<plot::Part>,
    cells: Option<[u32; 4]>,
    pub(super) child: u32,
}

impl ChartItem {
    /// The chart part's projection, read on first use.
    pub(super) fn summary(&self) -> Result<&Arc<Summary>> {
        self.part.get()
    }

    fn with_child(&self, child: usize) -> Self {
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
            Kind::Chart if (BASE.len()..CHART_PROPS.len()).contains(&index) => {
                summary.format(shared::extra(index - BASE.len()).0)
            },
            Kind::Chart => chart_value(summary, self.cells, *CHART_KEYS.get(index)?, &self.part),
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

fn chart_value<'a>(
    summary: &'a Summary,
    cells: Option<[u32; 4]>,
    key: ChartKey,
    part: &'a plot::Part,
) -> Option<Value<'a>> {
    match key {
        ChartKey::ChartType => summary
            .chart_type()
            .map(|name| Value::Text(Cow::Owned(name))),
        ChartKey::Title => summary
            .title
            .as_deref()
            .map(|title| Value::Text(Cow::Borrowed(title))),
        ChartKey::Legend => Some(Value::Text(Cow::Borrowed(shared::legend_name(
            summary.legend,
        )))),
        ChartKey::Categories => summary
            .categories()
            .map(|categories| Value::Text(Cow::Owned(categories.join(",")))),
        ChartKey::CatTitle => summary
            .axis(Role::Category)
            .and_then(|axis| axis.title.as_deref())
            .map(|title| Value::Text(Cow::Borrowed(title))),
        ChartKey::AxisTitle => summary
            .axis(Role::Value)?
            .title
            .as_deref()
            .map(|s| Value::Text(Cow::Borrowed(s))),
        ChartKey::AxisMin => summary.axis(Role::Value)?.min.and_then(Value::number),
        ChartKey::AxisMax => summary.axis(Role::Value)?.max.and_then(Value::number),
        ChartKey::MajorUnit => part.axis(summary.axis(Role::Value)?.id, 7),
        ChartKey::SeriesCount => Some(Value::Int(
            i64::try_from(summary.series.len()).unwrap_or(i64::MAX),
        )),
        ChartKey::X | ChartKey::Y | ChartKey::Width | ChartKey::Height => {
            let cells = cells?;
            let slot = match key {
                ChartKey::X => 0,
                ChartKey::Y => 1,
                ChartKey::Width => 2,
                _ => 3,
            };
            Some(Value::Int(i64::from(cells[slot])))
        },
    }
}

/// OfficeCLI's cell geometry of a two-cell anchor: `[x, y, width, height]`.
fn cells(placement: Option<Placement>) -> Option<[u32; 4]> {
    match placement? {
        Placement::TwoCell { from, to } => Some([
            from.col,
            from.row,
            to.col.saturating_sub(from.col),
            to.row.saturating_sub(from.row),
        ]),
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
        .map(|(index, part)| ChartItem {
            chart: u32::try_from(index).unwrap_or(u32::MAX),
            cells: cells(part.placement),
            part: Arc::new(plot::Part::new(part.xml, |xml| {
                xlsb::drawing::edit::plot_properties(xml).ok()
            })),
            child: 0,
        })
        .collect())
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
