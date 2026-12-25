//! Commands that build a worksheet's charts again.
//!
//! A chart is dumped only when its command gives the very same frame and
//! markup, so a chart that another program wrote usually stays out.

use litchi_xlsb::drawing::edit::{ChartPart, Placement};

use super::{Book, CHART_TABLE, workbook};
use crate::format::chart::defaults::Notices;
use crate::format::xlsb::chart::{ChartItem, SERIES_PROPS, item};
use crate::format::xlsb::node::{Item, Node};
use crate::format::xlsb::spec::Kind;
use crate::transaction::SemanticLimits;
use crate::{Key, Props};

/// The most chart markup one dump emits. The charts replay as one edit,
/// which keeps their markup in its history.
const MAX_MARKUP: usize = 4 * 1024 * 1024;

/// What a frame, its relationship and its content type add to the markup.
const FRAME: usize = 4 * 1024;

impl Node<'_> {
    /// The `add` properties of this worksheet's charts, and whether a chart
    /// is left out. `spent` counts the markup of all worksheets.
    pub(crate) fn dump_charts(&self, spent: &mut usize) -> (Vec<Props<'static>>, bool) {
        let Item::Sheet(sheet) = self.item() else {
            return (Vec::new(), false);
        };
        let Ok(charts) = sheet.handle.charts() else {
            return (Vec::new(), true);
        };
        let host = Book::staged(self.file(), sheet.handle.position().get(), (true, 0));
        let mut dumped = Vec::new();
        let mut skipped = false;
        for chart in charts {
            let cost = chart.xml.len().saturating_add(FRAME);
            let props = if spent.saturating_add(cost) <= MAX_MARKUP {
                rebuilt(&host, chart)
            } else {
                None
            };
            match props {
                Some(props) => {
                    *spent += cost;
                    dumped.push(props);
                },
                None => skipped = true,
            }
        }
        (dumped, skipped)
    }
}

/// Whether the markup can come from [`workbook::new_chart`], which puts no
/// line break after the XML declaration. Other writers do.
fn written_here(xml: &[u8]) -> bool {
    memchr::memmem::find(&xml[..xml.len().min(128)], b"?>")
        .is_some_and(|end| xml.get(end + 2) == Some(&b'<'))
}

/// The properties that build `chart` again.
fn rebuilt(host: &Book<'_>, chart: ChartPart) -> Option<Props<'static>> {
    if !written_here(&chart.xml) {
        return None;
    }
    let (name, xml) = (chart.name?, chart.xml);
    let Placement::TwoCell { from, to } = chart.placement? else {
        return None;
    };
    let chart = item(0, chart.placement, xml.clone());
    let mut props = first(&chart, name)?;
    let limits = SemanticLimits::default();
    let build = |props: &Props<'_>| {
        // Settings that the chart type does not use make a replay warn.
        let notices = Notices::begin();
        let built = workbook::new_chart(host, &CHART_TABLE, props, &limits).ok()?;
        notices.collect(Some(props), 0).is_empty().then_some(built)
    };
    let mut built = build(&props)?;
    if built.xml != xml {
        differences(&chart, &item(0, None, built.xml), &mut props);
        built = build(&props)?;
    }
    let at = &built.anchor;
    let same = built.xml == xml
        && !host.read_formula.get()
        && (at.from_col, at.from_row, at.to_col, at.to_row) == (from.col, from.row, to.col, to.row)
        && (at.from_col_offset, at.from_row_offset) == (from.col_offset, from.row_offset)
        && (at.to_col_offset, at.to_row_offset) == (to.col_offset, to.row_offset);
    host.read_formula.set(false);
    same.then_some(props)
}

/// The type, title, legend, place and data of a chart.
fn first(chart: &ChartItem, name: String) -> Option<Props<'static>> {
    let mut props = Props::new();
    for (index, spec) in CHART_TABLE.props.iter().enumerate() {
        let value = chart.value(Kind::Chart, index).map(|v| v.to_string());
        let value = match (spec.name, value) {
            ("chartType" | "title" | "x" | "y" | "width" | "height", value) => value,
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
fn differences(chart: &ChartItem, plain: &ChartItem, props: &mut Props<'static>) {
    for (index, spec) in CHART_TABLE.props.iter().enumerate() {
        let known = matches!(spec.name, "categories" | "legend");
        if known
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
    let Some(color) = SERIES_PROPS.iter().position(|spec| spec.name == "color") else {
        return;
    };
    for child in 0..chart.summary().map_or(0, |summary| summary.series.len()) {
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
