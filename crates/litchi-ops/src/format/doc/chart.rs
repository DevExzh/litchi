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

/// One allocation shared by the chart, its axis rows and its series rows.
/// Each row follows the corresponding property table.
pub(crate) struct Chart {
    values: Vec<Property>,
    axes: usize,
    series: usize,
}

const HEAD: usize = super::spec::chart::CHART.props.len();
const AXIS: usize = super::spec::chart::AXIS.props.len();
const SERIES: usize = super::spec::chart::SERIES.props.len();

impl Chart {
    fn new(
        chart: &litchi_xls::builder::Chart,
        details: &ChartDetails,
        title: Option<&str>,
        series: usize,
    ) -> Self {
        let axes = chart.axes.len();
        let mut values = Vec::with_capacity(HEAD + axes * AXIS + series * SERIES);
        values.extend([
            title.map(owned),
            xls_chart::family(chart).map(Value::Token),
            Some(Value::Int(series as i64)),
        ]);
        let mut counts = [0usize; 3];
        for axis in &chart.axes {
            counts[axis.kind as usize] += 1;
        }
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
                .filter(|_| counts[axis.kind as usize] == 1);
            let [min, max, major, minor] = xls_chart::scale(Some(axis), details.axes.get(i));
            values.extend([
                Some(Value::Token(role)),
                caption.map(owned),
                min,
                max,
                major,
                minor,
            ]);
        }
        Self {
            values,
            axes,
            series,
        }
    }

    fn push_series(
        &mut self,
        name: Option<String>,
        values: Property,
        categories: Property,
        counts: [u16; 2],
    ) {
        self.values.extend([
            name.map(Value::from),
            values,
            categories,
            Some(Value::Int(counts[0].into())),
            Some(Value::Int(counts[1].into())),
        ]);
    }

    pub(super) fn values(&self, node: &Node<'_>) -> &[Property] {
        let index = node
            .own_position()
            .expect("chart nodes have a position")
            .get();
        let (start, len) = match node.kind {
            Kind::Series => (HEAD + self.axes * AXIS + index * SERIES, SERIES),
            Kind::Axis => (HEAD + index * AXIS, AXIS),
            _ => (0, HEAD),
        };
        &self.values[start..start + len]
    }

    pub(super) fn text(&self, node: &Node<'_>) -> Option<&str> {
        self.values(node)[0].as_ref()?.as_str()
    }

    pub(super) fn count(&self) -> usize {
        self.series + self.axes
    }

    pub(super) fn children<'f>(
        self: &Arc<Self>,
        parent: &Node<'f>,
        wants: &dyn Fn(Kind) -> bool,
    ) -> Vec<Node<'f>> {
        let mut out = Vec::new();
        for (kind, len) in [(Kind::Series, self.series), (Kind::Axis, self.axes)] {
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

/// The charts of an object, or one chart without properties when its workbook
/// cannot be read, so that one object never hides the charts of the others.
/// Reading that chart by its path reports the reason.
pub(super) fn listed<'f>(parent: &Node<'f>, object: &Object) -> Result<Vec<Node<'f>>> {
    match nodes(parent, object) {
        Err(error)
            if matches!(
                error.code(),
                crate::Code::CorruptFile | crate::Code::UnsupportedCapability
            ) =>
        {
            let chart = Chart {
                values: std::iter::repeat_with(|| None).take(HEAD).collect(),
                axes: 0,
                series: 0,
            };
            let item = Item::Chart(Arc::new(chart));
            Ok(vec![parent.child(Kind::Chart, item, Position::new(0))])
        },
        other => other,
    }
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
        let book = litchi_xls::Package::from_ole_file_or_password_required(ole, Default::default())
            .map_err(damaged)?
            .map_err(|_| {
                crate::Error::new(
                    crate::Code::UnsupportedCapability,
                    "unlock the embedded Excel chart in Word before reading its values",
                )
            })?;
        for sheet in book.sheet_catalog().map_err(damaged)?.iter() {
            if sheet.kind() != litchi_xls::SheetKind::ChartSheet {
                continue;
            }
            for (source, details) in book
                .sheet_chart_sources(sheet.workbook_index())
                .map_err(damaged)?
            {
                let chart = &source.entry().chart;
                let data = source.series().map_err(damaged)?;
                // Trendlines and error bars are stored as series of their own.
                let plotted = data.iter().filter(|row| !row.auxiliary).count();
                let mut node = Chart::new(chart, &details, chart.title.as_deref(), plotted);
                if data.len() != chart.series.len() {
                    return Err(damaged(
                        "inconsistent series count in the embedded Excel chart",
                    ));
                }
                for (s, row) in chart.series.iter().zip(&data) {
                    if row.auxiliary {
                        continue;
                    }
                    node.push_series(
                        xls_chart::name(s, row),
                        xls_chart::points(row, CacheKind::Values),
                        xls_chart::points(row, CacheKind::Categories),
                        [s.value_count, s.category_count],
                    );
                }
                push(node);
            }
        }
    } else {
        let bytes = ole.open_stream(&["Workbook"]).map_err(damaged)?;
        let book = litchi_ograph::chart::Book::open(bytes, Default::default()).map_err(damaged)?;
        for input in book.charts().map_err(damaged)? {
            let graph = Graph::read(input.map_err(damaged)?).map_err(damaged)?;
            let title = graph.plot.title.as_deref();
            let series = graph.chart.series.len();
            let mut node = Chart::new(&graph.chart, &graph.details, title, series);
            for s in graph_series::series(&graph.plot) {
                let [categories, values] = s.points;
                node.push_series(
                    s.name,
                    values.map(Value::from),
                    categories.map(Value::from),
                    [s.values, s.categories],
                );
            }
            push(node);
        }
    }
    Ok(out)
}
