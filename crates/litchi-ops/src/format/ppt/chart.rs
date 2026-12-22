//! Microsoft Graph datasheets and chart settings behind OLE picture frames.

use super::elements::Series;
use crate::node::Value;
use litchi_ograph::chart::{Book, Cache, Link, Plot, Role, Source, ValueRef};
use litchi_xls::chart::{AxisKind, AxisLineKind, Graph, GroupKind, Kind};
use std::collections::HashMap;

pub(super) fn read(book: &Book) -> Option<(Plot, Vec<Option<Value<'static>>>)> {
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

pub(super) fn series(plot: &Plot) -> Vec<Series> {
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
                if count == 0 {
                    return None;
                }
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
                        match cells.get(&(index, point))? {
                            ValueRef::Number(v) => out.push_str(&v.to_string()),
                            ValueRef::Text(v) => out.push_str(v),
                            ValueRef::Blank => {},
                            _ => return None,
                        }
                    }
                    if out.len() > remaining {
                        return None;
                    }
                }
                remaining -= out.len();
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
