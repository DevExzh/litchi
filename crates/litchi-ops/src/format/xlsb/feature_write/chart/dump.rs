//! Commands that build a worksheet's charts again.
//!
//! A chart is dumped only when its command gives the very same frame and
//! markup, so a chart that another program wrote usually stays out.

use crate::format::xlsb::{XlsbOwner, node::SheetHandle, projection};
use litchi_xlsb::builder::chart::Anchor;

use super::{Book, CHART_TABLE, workbook};
use crate::format::chart::defaults::Notices;
use crate::format::xlsb::chart::{ChartItem, SERIES_PROPS, item};
use crate::format::xlsb::node::{Item, Node};
use crate::format::xlsb::spec::Kind;
use crate::transaction::SemanticLimits;
use crate::{Key, Props};

impl Node<'_> {
    /// The count includes charts the visitor could not reproduce.
    pub(crate) fn dump_charts(
        &self,
        spent: &mut usize,
        emit: &mut dyn FnMut(usize, Props<'static>),
    ) -> crate::Result<usize> {
        let Item::Sheet(sheet) = self.item() else {
            return Ok(0);
        };
        let index = sheet.handle.position().get();
        let host = Book::staged(self.file(), index, (true, 0));
        let mut visit = |position, name, anchor, xml: &[u8]| {
            if let Some(props) = rebuilt(&host, name, anchor, xml) {
                emit(position, props);
            }
            host.read_formula.set(false);
        };
        Ok(match &sheet.handle {
            SheetHandle::Eager { file, .. } => match &file.0.owner {
                XlsbOwner::Eager(p) => {
                    projection(p)?.visit_charts_for_dump(index, spent, &mut visit)?
                },
                XlsbOwner::Source(_) => return Ok(0),
            },
            SheetHandle::Source { sheet, .. } => sheet.visit_charts_for_dump(spent, &mut visit)?,
        })
    }
}

/// Whether the markup can come from [`workbook::new_chart`], which puts no
/// line break after the XML declaration. Other writers do.
fn written_here(xml: &[u8]) -> bool {
    memchr::memmem::find(&xml[..xml.len().min(128)], b"?>")
        .is_some_and(|end| xml.get(end + 2) == Some(&b'<'))
}

/// The properties that build `chart` again.
fn rebuilt(host: &Book<'_>, name: String, anchor: Anchor, xml: &[u8]) -> Option<Props<'static>> {
    if !written_here(xml) {
        return None;
    }
    let mut chart = item(0, None, xml.to_vec());
    chart.cells = Some(workbook::anchor_cells(&anchor));
    let mut props = first(&chart, name)?;
    let limits = SemanticLimits::default();
    let build = |props: &Props<'_>| {
        // Settings that the chart type does not use make a replay warn.
        let notices = Notices::begin();
        let built = workbook::new_chart(host, &CHART_TABLE, props, &limits).ok()?;
        notices.collect(Some(props), 0).is_empty().then_some(built)
    };
    let mut built = build(&props)?;
    let variant = chart.summary().ok()?.variant;
    let matches = |rebuilt: &[u8]| match variant {
        Some(v) => crate::format::chart::layout::replays(v.kind, xml, rebuilt),
        None => xml == rebuilt,
    };
    if !matches(&built.xml) {
        differences(&chart, &item(0, None, built.xml), xml, &mut props);
        built = build(&props)?;
        if !matches(&built.xml) {
            return None;
        }
    }
    (!host.read_formula.get() && built.anchor == anchor).then_some(props)
}

/// The type, title, legend, place and data of a chart.
fn first(chart: &ChartItem, name: String) -> Option<Props<'static>> {
    let mut props = Props::new();
    for (index, spec) in CHART_TABLE.props.iter().enumerate() {
        let value = chart.value(Kind::Chart, index).map(|v| v.to_string());
        let value = match (spec.name, value) {
            ("chartType" | "title" | "x" | "y" | "width" | "height" | "referenceline", value) => {
                value
            },
            ("legend", value) => Some(value.unwrap_or_else(|| "none".to_owned())),
            _ => None,
        };
        if let Some(value) = value {
            props.push(Key::wire(spec.name), value);
        }
    }
    props.push(Key::wire("name"), name);
    let count = chart.summary().ok()?.series.len();
    let read = |child: usize, wanted: &str| {
        let index = SERIES_PROPS.iter().position(|spec| spec.name == wanted)?;
        let series = chart.with_child(child);
        Some(series.value(Kind::Series, index)?.to_string())
    };
    if let Some(categories) = read(0, "categoriesRef") {
        let last = read(count.checked_sub(1)?, "valuesRef")?;
        props.push(Key::wire("dataRange"), block(&categories, &last)?);
        return Some(props);
    }
    if let Some(categories) = read(0, "categories") {
        props.push(Key::wire("categories"), categories);
    }
    for child in 0..count {
        let number = child + 1;
        if let Some(name) = read(child, "name") {
            props.push(Key::wire(format!("series{number}.name")), name);
        }
        let values = read(child, "valuesRef").or_else(|| read(child, "values"))?;
        props.push(Key::wire(format!("series{number}.values")), values);
    }
    Some(props)
}

/// The block of cells from the header row above the categories to the last
/// value.
fn block(categories: &str, last: &str) -> Option<String> {
    let (sheet, categories) = categories.rsplit_once('!')?;
    let first = categories.split(':').next()?;
    let (column, row) = first.rsplit_once('$')?;
    let header = row.parse::<u32>().ok()?.checked_sub(1).filter(|&r| r > 0)?;
    let end = last.rsplit(['!', ':']).next()?;
    Some(format!("{sheet}!{column}${header}:{end}"))
}

/// Add the settings of `chart` that `plain` does not have.
fn differences(chart: &ChartItem, plain: &ChartItem, xml: &[u8], props: &mut Props<'static>) {
    let Ok(summary) = chart.summary() else { return };
    let separate_fill =
        memchr::memmem::find(xml, b"<c:dPt>").is_some() && summary.dump_point_style(props);
    let numbered = summary.series.len() <= 3
        && (0..summary.series.len()).any(|i| summary.series_value(i, "marker").is_some());
    for (index, spec) in CHART_TABLE.props.iter().enumerate() {
        let known = matches!(spec.name, "categories" | "legend");
        if known
            || (spec.name == "lineWidth" && props.get(Key::wire("seriesOutline")).is_some())
            || (numbered && spec.name == "markerSize" && summary.automatic_size())
            || (numbered && matches!(spec.name, "marker" | "showMarker" | "showMarkers"))
            || (!numbered && spec.name.starts_with("series") && spec.name.ends_with(".marker"))
            || (spec.name == "colors" && (separate_fill || summary.individual_slices(xml)))
            || matches!(spec.name, "plotLayout" | "titleLayout" | "legendLayout")
            || !(spec.access.add && spec.access.get)
            || props.get(Key::wire(spec.name)).is_some()
        {
            continue;
        }
        let read = |chart: &ChartItem| chart.value(Kind::Chart, index).map(|v| v.to_string());
        if let Some(value) = read(chart)
            && read(plain).as_ref() != Some(&value)
        {
            props.push(Key::wire(spec.name), value);
        }
    }
    summary.finish_point_dump(xml, props);
    let Some(color) = SERIES_PROPS.iter().position(|spec| spec.name == "color") else {
        return;
    };
    for child in 0..summary.series.len() {
        if child == 0 && separate_fill {
            continue;
        }
        let read = |chart: &ChartItem| {
            let series = chart.with_child(child);
            series.value(Kind::Series, color).map(|v| v.to_string())
        };
        if let Some(value) = read(chart)
            && read(plain).as_ref() != Some(&value)
        {
            props.push(Key::wire(format!("series{}.color", child + 1)), value);
        }
    }
}
