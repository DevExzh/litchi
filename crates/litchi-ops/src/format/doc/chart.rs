//! Chart children of an embedded object. Opening the workbook is reserved
//! for chart traversal, independent of the field's preview and extraction.

use super::node::{Item, Node};
use super::ole::Object;
use super::spec::Kind;
use crate::Result;
use crate::extract::damaged;
use crate::format::{graph_series, xls_chart};
use crate::node::Value;
use litchi_core::Position;
use litchi_xls::chart::{AxisKind, CacheKind, ChartDetails, Graph};
use std::sync::Arc;

type Property = Option<Value<'static>>;

pub(crate) struct Chart {
    properties: [Property; 3],
    series: Vec<[Property; 5]>,
    axes: Vec<[Property; 6]>,
}

impl Chart {
    fn new(
        chart: &litchi_xls::builder::Chart,
        details: &ChartDetails,
        title: Option<&str>,
    ) -> Self {
        let mut axes = Vec::new();
        for (i, axis) in chart.axes.iter().enumerate() {
            let role = match axis.kind {
                AxisKind::CategoryOrHorizontal => "category",
                AxisKind::ValueOrVertical => "value",
                AxisKind::Series => "series",
            };
            // BIFF captions are keyed by role, not by the ordinal of a
            // primary or secondary axis. Don't assign an ambiguous title.
            let caption = details
                .axis_title(axis.kind)
                .filter(|_| chart.axes.iter().filter(|a| a.kind == axis.kind).count() == 1);
            let [min, max, major, minor] = xls_chart::scale(Some(axis), details.axes.get(i));
            axes.push([
                Some(Value::Token(role)),
                caption.map(owned),
                min,
                max,
                major,
                minor,
            ]);
        }
        Self {
            properties: [
                title.map(owned),
                xls_chart::family(chart).map(Value::Token),
                Some(Value::Int(chart.series.len() as i64)),
            ],
            series: Vec::new(),
            axes,
        }
    }

    pub(super) fn values(&self, node: &Node<'_>) -> &[Property] {
        let index = node
            .own_position()
            .expect("chart nodes have a position")
            .get();
        match node.kind {
            Kind::Series => &self.series[index],
            Kind::Axis => &self.axes[index],
            _ => &self.properties,
        }
    }

    pub(super) fn text(&self, node: &Node<'_>) -> Option<&str> {
        self.values(node)[0].as_ref()?.as_str()
    }

    pub(super) fn count(&self) -> usize {
        self.series.len() + self.axes.len()
    }

    pub(super) fn children<'f>(
        self: &Arc<Self>,
        parent: &Node<'f>,
        wants: &dyn Fn(Kind) -> bool,
    ) -> Vec<Node<'f>> {
        let mut out = Vec::new();
        for (kind, len) in [
            (Kind::Series, self.series.len()),
            (Kind::Axis, self.axes.len()),
        ] {
            if wants(kind) {
                for i in 0..len {
                    out.push(parent.child(kind, Item::Chart(self.clone()), Position::new(i)));
                }
            }
        }
        out
    }
}

fn owned(s: &str) -> Value<'static> {
    Value::from(s.to_owned())
}

pub(super) fn nodes<'f>(parent: &Node<'f>, object: &Object) -> Result<Vec<Node<'f>>> {
    let mut out = Vec::new();
    let Some(program) = object.program.as_deref() else {
        return Ok(out);
    };
    let base = match program.rsplit_once('.') {
        Some((base, version))
            if !version.is_empty() && version.bytes().all(|b| b.is_ascii_digit()) =>
        {
            base
        },
        _ => program,
    };
    let excel = base.eq_ignore_ascii_case("Excel.Chart");
    if !excel
        && !base.eq_ignore_ascii_case("MSGraph.Chart")
        && !base.eq_ignore_ascii_case("MSGraph")
    {
        return Ok(out);
    }
    let Some(bytes) = object.compound(parent)? else {
        return Ok(out);
    };
    let mut ole = litchi_cfb::OleFile::open(std::io::Cursor::new(bytes), Default::default())
        .map_err(damaged)?;
    let mut push = |chart| {
        out.push(parent.child(
            Kind::Chart,
            Item::Chart(Arc::new(chart)),
            Position::new(out.len()),
        ));
    };
    if excel {
        let book = litchi_xls::Package::from_ole_file(ole, Default::default()).map_err(damaged)?;
        for sheet in book.sheet_catalog().map_err(damaged)?.iter() {
            if sheet.kind() != litchi_xls::SheetKind::ChartSheet {
                continue;
            }
            for (source, details) in book
                .sheet_chart_sources(sheet.workbook_index())
                .map_err(damaged)?
            {
                let chart = &source.entry().chart;
                let mut node = Chart::new(chart, &details, chart.title.as_deref());
                let data = source.series().map_err(damaged)?;
                for (s, row) in chart.series.iter().zip(&data) {
                    node.series.push([
                        xls_chart::name(s, row).map(Value::from),
                        xls_chart::points(row, CacheKind::Values),
                        xls_chart::points(row, CacheKind::Categories),
                        Some(Value::Int(s.value_count.into())),
                        Some(Value::Int(s.category_count.into())),
                    ]);
                }
                push(node);
            }
        }
    } else {
        let bytes = ole.open_stream(&["Workbook"]).map_err(damaged)?;
        let book = litchi_ograph::chart::Book::open(bytes, Default::default()).map_err(damaged)?;
        for input in book.charts().map_err(damaged)? {
            let graph = Graph::read(input.map_err(damaged)?).map_err(damaged)?;
            let mut node = Chart::new(&graph.chart, &graph.details, graph.plot.title.as_deref());
            for s in graph_series::series(&graph.plot) {
                let [categories, values] = s.points;
                node.series.push([
                    s.name.map(Value::from),
                    values.map(Value::from),
                    categories.map(Value::from),
                    Some(Value::Int(s.values.into())),
                    Some(Value::Int(s.categories.into())),
                ]);
            }
            push(node);
        }
    }
    Ok(out)
}
