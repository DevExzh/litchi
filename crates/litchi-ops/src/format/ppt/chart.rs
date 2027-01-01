//! Microsoft Graph datasheets and chart settings behind OLE picture frames.

use super::node::length;
use crate::Result;
use crate::node::Value;
use crate::node::spec::PropSpec;
use litchi_ograph::chart::{Book, Cache, Link, Plot, Role, Source, ValueRef};
use litchi_xls::chart::{AxisKind, AxisLineKind, Graph, GroupKind, Kind};
use std::borrow::Cow;
use std::collections::HashMap;

fn read(book: &Book) -> Option<(Plot, Vec<Option<Value<'static>>>)> {
    if book.len() != 1 {
        return None;
    }
    let input = book.charts().ok()?.next()?.ok()?;
    let Ok(graph) = Graph::read(input) else {
        return Some((input.graph_plot().ok()?, Vec::new()));
    };
    let c = &graph.chart;
    let unique = |kind| {
        let mut axes = c.axes.iter().filter(|a| a.kind == kind);
        let axis = axes.next()?;
        axes.next().is_none().then_some(axis)
    };
    let axis = unique(AxisKind::ValueOrVertical);
    let scale = axis.and_then(|a| a.scale.as_ref());
    let field = |mask, value: fn(&litchi_xls::chart::Scale) -> Option<Value<'static>>| {
        scale.filter(|s| s.flags & mask == 0).and_then(value)
    };
    let title = |kind| {
        graph
            .details
            .axis_title(unique(kind)?.kind)
            .map(|s| Value::from(s.to_owned()))
    };
    let line = |kind| {
        axis.map(|a| {
            Value::Token(if a.has_visible_line(kind) {
                "true"
            } else {
                "none"
            })
        })
    };
    let group = match c.groups.as_slice() {
        [group] => Some(group),
        _ => None,
    };
    let (gap, overlap) = match group.map(|g| &g.kind) {
        Some(GroupKind::Bar { gap, overlap, .. }) => (
            Some(Value::Int(i64::from(*gap))),
            (!c.is_3d()).then(|| Value::Int(-i64::from(*overlap))),
        ),
        _ => (None, None),
    };
    let vary = group
        .filter(|_| {
            c.series.len() == 1 && !matches!(c.kind(), Kind::Area | Kind::Stock | Kind::Surface)
        })
        .map(|g| Value::Bool(g.vary_colors));
    Some((
        graph.plot,
        vec![
            field(1, |s| Value::number(s.minimum)),
            field(2, |s| Value::number(s.maximum)),
            field(4, |s| Value::number(s.major)),
            field(8, |s| Value::number(s.minor)),
            title(AxisKind::CategoryOrHorizontal),
            title(AxisKind::ValueOrVertical),
            gap,
            overlap,
            vary,
            scale.map(|s| {
                Value::Token(if s.flags & 0x40 != 0 {
                    "maxMin"
                } else {
                    "minMax"
                })
            }),
            line(AxisLineKind::MajorGridlines),
            line(AxisLineKind::MinorGridlines),
        ],
    ))
}

fn series(plot: &Plot) -> Vec<Series> {
    let mut cells = HashMap::with_capacity(plot.cells.len());
    for cell in &plot.cells {
        if let Cache::Graph { row, col, .. } = cell {
            let key = if plot.series_in_rows {
                (row.get(), col.get())
            } else {
                (col.get(), row.get())
            };
            cells.insert(key, cell.value());
        }
    }
    let selection = if plot.series_in_rows {
        &plot.columns
    } else {
        &plot.rows
    };
    let selected: Vec<_> = selection.iter().flat_map(|&(a, b)| a.max(1)..b).collect();
    // Multiple series can refer to the same labels. Bound expanded output
    // independently of the number of cells physically stored.
    let mut remaining = litchi_ograph::Limits::default().max_workbook_bytes;
    plot.series
        .iter()
        .map(|s| {
            let categories = s.category_count.get();
            let values = s.value_count.get();
            let binding = |role| match s.ai.get(role).link() {
                Link::Graph {
                    row_col, source, ..
                } => Some((row_col.get(), *source)),
                _ => None,
            };
            let name = s.ai.get(Role::Name).text().or_else(|| {
                match cells.get(&(binding(Role::Name)?.0, 0)) {
                    Some(ValueRef::Text(s)) => Some(*s),
                    _ => None,
                }
            });
            let mut join = |role, count| {
                let (index, source) = binding(role)?;
                let mut out = String::new();
                let mut present = false;
                for i in 0..count {
                    let point = if selection.is_empty() {
                        i + 1
                    } else {
                        *selected.get(usize::from(i))?
                    };
                    if i > 0 {
                        out.push(',');
                    }
                    if source == Source::Automatic && role == Role::Categories {
                        out.push_str(&point.to_string());
                    } else {
                        // Graph omits empty cells. Keep the separator for
                        // every position, including leading and trailing gaps.
                        match cells.get(&(index, point)) {
                            Some(ValueRef::Number(v)) => out.push_str(&v.to_string()),
                            Some(ValueRef::Text(v)) => out.push_str(v),
                            Some(ValueRef::Blank) | None => continue,
                            _ => return None,
                        }
                    }
                    present = true;
                    if out.len() > remaining {
                        return None;
                    }
                }
                if !present {
                    return None;
                }
                remaining = remaining.checked_sub(out.len())?;
                Some(out)
            };
            Series {
                name: name.map(str::to_owned),
                categories,
                values,
                points: [
                    join(Role::Categories, categories),
                    join(Role::Values, values),
                ],
            }
        })
        .collect()
}

/// What a chart node reads: its frame and its first chart substream.
#[derive(Debug)]
pub(crate) struct ChartSummary {
    pub(super) frame_index: Option<usize>,
    zorder: Option<usize>,
    pub(super) shape_id: u32,
    alt: Option<String>,
    name: Option<String>,
    pub(super) bounds: Option<(i32, i32, i32, i32)>,
    pub(super) info: litchi_ppt::chart::Info,
    pub(super) settings: Vec<Option<Value<'static>>>,
    pub(super) series: Option<Vec<Series>>,
    chart_type: Option<&'static str>,
    pub(super) title: Option<String>,
}

#[derive(Debug)]
pub(super) struct Series {
    pub(super) name: Option<String>,
    pub(super) categories: u16,
    pub(super) values: u16,
    pub(super) points: [Option<String>; 2],
}

/// The PPTX `chartType` name of an MS-OGRAPH chart group family.
fn chart_type(family: litchi_ppt::chart::semantic::Family) -> &'static str {
    use litchi_ppt::chart::semantic::Family;
    let stacked = |stacked: bool, percent: bool, name: &'static [&'static str; 3]| {
        if percent {
            name[2]
        } else if stacked {
            name[1]
        } else {
            name[0]
        }
    };
    match family {
        Family::Bar { flags, .. } if flags & 0x0001 != 0 => stacked(
            flags & 0x0002 != 0,
            flags & 0x0004 != 0,
            &["bar", "stackedBar", "percentStackedBar"],
        ),
        Family::Bar { flags, .. } => stacked(
            flags & 0x0002 != 0,
            flags & 0x0004 != 0,
            &["column", "stackedColumn", "percentStackedColumn"],
        ),
        Family::Line { flags } => stacked(
            flags & 0x0001 != 0,
            flags & 0x0002 != 0,
            &["line", "stackedLine", "percentStackedLine"],
        ),
        Family::Area { flags } => stacked(
            flags & 0x0001 != 0,
            flags & 0x0002 != 0,
            &["area", "stackedArea", "percentStackedArea"],
        ),
        Family::Pie { hole, .. } if hole > 0 => "doughnut",
        Family::Pie { .. } => "pie",
        Family::OfPie { options } => match options.kind() {
            litchi_ograph::record::of_pie::Kind::Pie => "pieOfPie",
            litchi_ograph::record::of_pie::Kind::Bar => "barOfPie",
        },
        Family::Scatter { flags, .. } if flags & 0x0001 != 0 => "bubble",
        Family::Scatter { .. } => "scatter",
        Family::Radar { .. } => "radar",
        Family::Surface { .. } => "surface",
    }
}

/// Only a named chart or series query expands Graph objects whose OLE
/// package also holds preview streams. Wildcards keep the strict inventory.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum Domain {
    Strict,
    Named,
}

impl<'f> super::Nav<'f> {
    pub(crate) fn query<'q>(
        mut self,
        selector: impl crate::query::IntoQuery<'q>,
    ) -> Result<crate::query::walk::Walk<'q, 'f, Self>> {
        use super::spec::Kind;
        use crate::path::navigate::ElementKind;
        let plan = selector.into_query()?.into_plan::<Self>()?;
        let named = |kind: Kind| 1u128 << kind.ordinal();
        if plan
            .compounds
            .iter()
            .any(|test| test.kinds == named(Kind::Chart) || test.kinds == named(Kind::Series))
        {
            self.charts = Domain::Named;
        }
        // A selector for paragraphs or runs alone keeps selecting those of
        // shapes, and in `run, table` the table is another result. A table,
        // row or cell around them also selects the text in cells.
        let grid = [Kind::Table, Kind::Row, Kind::Cell];
        self.cell_text = matches!(&plan.scope, crate::query::plan::ScopePlan::Path(path)
        if path.steps().iter().any(|step| {
            Kind::VOCABULARY.canonical(step.name())
                .is_some_and(|name| grid.iter().any(|kind| kind.name() == name))
        })) || plan.chains.iter().any(|chain| {
            let start = chain.first as usize;
            plan.links[start..start + chain.len as usize]
                .iter()
                .enumerate()
                .any(|(at, link)| {
                    let test = &plan.compounds[link.compound as usize];
                    (at > 0 || !test.has.is_empty())
                        && grid.iter().any(|&kind| test.kinds == named(kind))
                })
        });
        crate::query::walk::Walk::new(self, plan)
    }
}

/// The charts of the slide at `slide`, in inventory order.
pub(super) fn slide_charts(
    file: &super::Ppt,
    slide: usize,
    domain: Domain,
) -> Result<Vec<ChartSummary>> {
    let reader = file.reader()?;
    let inventory = litchi_ppt::chart::on_slide(reader, slide + 1)?;
    let shapes = match reader.slide_at(slide)? {
        Some(selected) => selected.shared_shapes()?,
        None => return Ok(Vec::new()),
    };
    let mut out = Vec::new();
    // Keep every existing ordinal. Append frames with extra OLE streams
    // (notably OlePres) after the strict standalone inventory.
    let charts = inventory
        .on_slide(slide + 1)
        .map(|c| (c.info(), c.kind(), Some(c)));
    let others = inventory
        .failures()
        .filter(|_| domain == Domain::Named)
        .map(|f| (f.info(), f.kind(), None));
    for (info, kind, chart) in charts.chain(others) {
        let Some(frame) = info.frame() else {
            continue;
        };
        let frame_index = shapes.iter().position(|shape| shape.id() == frame.shape());
        let shape = frame_index.map(|i| &shapes[i]);
        let bounds = match shape {
            Some(litchi_ppt::shapes::ShapeEnum::Picture(picture)) => {
                let properties = picture.properties();
                Some((
                    properties.x,
                    properties.y,
                    properties.width,
                    properties.height,
                ))
            },
            _ => None,
        };
        let graph = if kind == litchi_ppt::chart::Kind::Graph {
            let book;
            let source = if let Some(g) = chart.and_then(|c| c.as_graph()) {
                Some(g.book())
            } else {
                book = litchi_ppt::chart::graph_book(reader, info.persist_id()).ok();
                book.as_ref()
            };
            source.and_then(read)
        } else {
            None
        };
        let semantic = chart
            .filter(|_| graph.is_none())
            .and_then(|c| c.semantic_chart(0).ok().flatten());
        let mut summary = ChartSummary {
            frame_index,
            zorder: shape.and_then(|s| s.source_index()).map(|i| i + 1),
            info: info.clone(),
            settings: Vec::new(),
            series: semantic.as_ref().map(|model| {
                model
                    .series()
                    .iter()
                    .map(|s| Series {
                        name: s.ai.get(Role::Name).text().map(str::to_owned),
                        points: [None, None],
                        categories: s.category_count.get(),
                        values: s.value_count.get(),
                    })
                    .collect()
            }),
            shape_id: frame.shape(),
            alt: shape.and_then(|p| p.description()).map(str::to_owned),
            name: shape.and_then(super::node::shape_name).map(str::to_owned),
            bounds,
            chart_type: semantic
                .as_ref()
                .and_then(|chart| chart.groups().first())
                .map(|group| chart_type(group.family)),
            title: semantic.and_then(|chart| chart.title().map(str::to_owned)),
        };
        if let Some((plot, settings)) = graph {
            summary.settings = settings;
            summary.chart_type = plot.families.first().copied().map(chart_type);
            summary.series = Some(series(&plot));
            summary.title = plot.title.or(summary.title);
        }
        out.push(summary);
    }
    Ok(out)
}

impl ChartSummary {
    pub(super) fn series_values(&self, index: usize, props: &[PropSpec]) -> Vec<Option<Value<'_>>> {
        props
            .iter()
            .map(|p| {
                let series = self.series.as_ref()?.get(index)?;
                match p.name {
                    "name" => series
                        .name
                        .as_deref()
                        .map(|s| Value::Text(Cow::Borrowed(s))),
                    "values" => series.points[1].as_deref().map(Value::from),
                    "categories" => series.points[0].as_deref().map(Value::from),
                    "valueCount" => Some(Value::Int(i64::from(series.values))),
                    "categoryCount" => Some(Value::Int(i64::from(series.categories))),
                    _ => None,
                }
            })
            .collect()
    }
    pub(super) fn values(&self, props: &[PropSpec]) -> Vec<Option<Value<'_>>> {
        props
            .iter()
            .enumerate()
            .map(|(i, prop)| match prop.name {
                "zorder" => self.zorder.map(super::node::count),
                "id" => Some(Value::Int(i64::from(self.shape_id))),
                "alt" => self.alt.as_deref().map(|s| Value::Text(Cow::Borrowed(s))),
                "name" => self
                    .name
                    .as_deref()
                    .map(|name| Value::Text(Cow::Borrowed(name))),
                "x" => self.bounds.map(|bounds| length(bounds.0)),
                "y" => self.bounds.map(|bounds| length(bounds.1)),
                "width" => self.bounds.map(|bounds| length(bounds.2)),
                "height" => self.bounds.map(|bounds| length(bounds.3)),
                "chartType" => self.chart_type.map(Value::Token),
                "progId" => self.info.program().map(Value::from),
                "objectId" => Some(Value::Int(i64::from(self.info.object_id()))),
                "persistId" => Some(Value::Int(i64::from(self.info.persist_id()))),
                "seriesCount" => self
                    .series
                    .as_ref()
                    .map(|series| super::node::count(series.len())),
                "title" => self
                    .title
                    .as_deref()
                    .map(|title| Value::Text(Cow::Borrowed(title))),
                "categories" => {
                    let series = self.series.as_ref()?;
                    let labels = series.first()?.points[0].as_deref()?;
                    series
                        .iter()
                        .all(|s| s.points[0].as_deref() == Some(labels))
                        .then(|| Value::from(labels))
                },
                _ => self.settings.get(i.checked_sub(14)?).cloned().flatten(),
            })
            .collect()
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn graph_omits_cells_without_collapsing_the_remaining_points() {
        let deck = litchi_ppt::Package::from_bytes(include_bytes!(
            "../../../../../test-data/ole/ppt/graph-freeform.ppt"
        ))
        .unwrap();
        let ppt = deck.presentation().unwrap();
        for (missing, values, labels) in [
            (1, ",3,7.25", ",South,West"),
            (2, "5.5,,7.25", "North,,West"),
            (3, "5.5,3,", "North,South,"),
        ] {
            let mut plot = litchi_ppt::chart::graph_plot(&ppt, 4).unwrap();
            plot.cells
                .retain(|c| !matches!(c, Cache::Graph { col, .. } if col.get()==missing));
            let data = series(&plot);
            assert_eq!(data[0].points[1].as_deref(), Some(values));
            assert_eq!(data[0].points[0].as_deref(), Some(labels));
            for cell in &mut plot.cells {
                if let Cache::Graph { value, .. } = cell {
                    *value = litchi_ograph::chart::Value::Blank;
                }
            }
            assert_eq!(series(&plot)[0].points, [None, None]);
            plot.cells.clear();
            assert_eq!(series(&plot)[0].points, [None, None]);
        }
    }
}
