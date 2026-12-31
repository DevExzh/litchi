//! Series and selected datasheet cells of embedded Microsoft Graph charts.

use litchi_ograph::chart::{Cache, Link, Plot, Role, Source, ValueRef};
use std::collections::HashMap;

#[derive(Debug)]
pub(super) struct Series {
    pub(super) name: Option<String>,
    pub(super) categories: u16,
    pub(super) values: u16,
    pub(super) points: [Option<String>; 2],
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
