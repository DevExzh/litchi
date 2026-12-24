//! Generate saved result cells and the corresponding axis records together.

use std::collections::BTreeMap;

use super::calculate::{Axis, Datum, Summary};
use super::view::{View, items};
use super::{Create, Source, bad, unsupported};
use crate::cell::{Content, ErrorValue, Number, Value};
use crate::pivot::{Layout, cache::Item, fields::AxisField, styles::Location};
use crate::raw::worksheet::edit::Action;
use crate::{Address, Rect, Result};

pub(super) struct Grid {
    pub area: Rect,
    pub cells: BTreeMap<Address, Action>,
    pub view: View,
}

fn member(row: &[Item], field: u32) -> u32 {
    let Item::Index(index) = row[field as usize] else {
        unreachable!("all source fields are interned")
    };
    index
}

fn key(row: &[Item], fields: &[AxisField], out: &mut Vec<u32>) {
    out.clear();
    for field in fields {
        out.push(member(row, field.x));
    }
}

fn label(item: &Item) -> Result<Value> {
    Ok(match item {
        Item::Missing => Value::text("(blank)"),
        Item::Number(n) => Value::Number(Number::new(n.to_string())?),
        Item::Boolean(b) => Value::Bool(*b),
        Item::DateTime(d) => Value::date(d.clone())?,
        Item::Error(e) => Value::Error(ErrorValue::parse(e)),
        _ => Value::text(item.as_string()),
    })
}

impl Grid {
    pub(super) fn build(source: &Source, request: &Create, anchor: Address) -> Result<Self> {
        let s = &request.settings;
        let layout = s.layout.unwrap_or(Layout::Compact);
        if layout == Layout::Classic {
            return Err(unsupported(
                "layout",
                "classic drop zones are unavailable on creation",
            ));
        }
        let compact = layout == Layout::Compact;
        let outline = layout != Layout::Tabular;
        let subtotals = s.subtotals.or(s.default_subtotal).unwrap_or(true);
        let mut view = View::bind(source, request, layout, subtotals)?;
        let nr = view.rows.len();
        let nc = view.cols.len();
        let np = view.pages.len();
        let measures = view.data.len();
        let multi = measures > 1;
        let mut rows = Axis::new(s.row_grand_totals.unwrap_or(true), subtotals);
        let mut cols = Axis::new(s.col_grand_totals.unwrap_or(true), subtotals);
        let records = &source.records.records;
        if ((nr + 1) * (nc + 1) * measures).saturating_mul(records.len()) > 16_000_000
            || (nr * nr + nc * nc).saturating_mul(records.len()) > 32_000_000
        {
            return Err(unsupported("values", "too many pivot group combinations"));
        }
        let mut path = Vec::new();
        for record in records {
            key(&record.values, &view.rows, &mut path);
            rows.include(&path);
            key(&record.values, &view.cols, &mut path);
            cols.include(&path);
        }
        let row_ids = rows.order(outline);
        let col_ids = cols.order(false);
        let left = anchor.column().get() as usize;
        let top = anchor.row().get() as usize + np + usize::from(np > 0);
        let dx = if nr == 0 && nc == 0 {
            0
        } else if compact {
            1
        } else {
            nr.max(1)
        };
        let dy = 1 + nc + usize::from(multi);
        let width = dx + col_ids.len() * measures;
        let height = dy + row_ids.len();
        if !compact && nc > width - dx {
            return Err(unsupported(
                "cols",
                "not enough result columns for the field headings",
            ));
        }
        if width.saturating_mul(height) > 1_000_000 {
            return Err(unsupported(
                "position",
                "pivot output exceeds one million cells",
            ));
        }
        let area = Rect::new(
            anchor,
            (top + height) as u32,
            (left + width.max(if np > 0 { 2 } else { 1 })) as u32,
        )
        .map_err(|_| bad("position", "pivot output exceeds worksheet bounds"))?;
        let location = Rect::at(top as u32, left as u32, area.end().0, (left + width) as u32)?;
        view.location = Location {
            reference: location.a1(),
            first_header_row: 1,
            first_data_row: dy as u32,
            first_data_col: dx as u32,
            row_page_count: (np > 0).then_some(np as u32),
            col_page_count: (np > 0).then_some(1),
        };
        view.row_items = items(&rows, &row_ids, nr, outline, 1);
        view.col_items = items(&cols, &col_ids, nc, false, measures);
        let columns = &source.cache.cache_fields;
        // Allocate only visible lines. Each axis has already assigned the
        // output slot of every group that contributes a value.
        let stride = col_ids.len() * measures;
        let mut summaries = vec![Summary::default(); row_ids.len() * stride];
        let (mut r, mut c) = (Vec::new(), Vec::new());
        for record in records {
            let row = &record.values;
            key(row, &view.rows, &mut path);
            rows.contributors(&path, &mut r);
            key(row, &view.cols, &mut path);
            cols.contributors(&path, &mut c);
            for (m, data) in view.data.iter().enumerate() {
                let field = data.fld as usize;
                let index = member(row, data.fld) as usize;
                let item = &columns[field].shared_items[index];
                let value = match item {
                    Item::Missing => Datum::Missing,
                    Item::Number(n) => Datum::Number(*n),
                    Item::Boolean(b) => Datum::Number(f64::from(*b)),
                    Item::DateTime(_) => match source.serials[field].get(index) {
                        Some(Some(n)) => Datum::Number(*n),
                        _ if matches!(
                            data.subtotal,
                            crate::pivot::fields::Subtotal::Count
                                | crate::pivot::fields::Subtotal::CountNums
                        ) =>
                        {
                            Datum::Number(0.0)
                        },
                        _ => {
                            return Err(unsupported(
                                "values",
                                "date arithmetic requires numeric worksheet dates",
                            ));
                        },
                    },
                    Item::Error(e) => Datum::Error(e),
                    _ => Datum::Other,
                };
                for &i in &r {
                    for &j in &c {
                        summaries[i * stride + j * measures + m].add(value);
                    }
                }
            }
        }
        let mut cells = BTreeMap::new();
        let mut bytes = 0usize;
        let mut put = |y: usize, x: usize, value: Value| -> Result<()> {
            if let Value::Text(t) = &value {
                bytes += t.as_str().len();
                if bytes > 32 * 1024 * 1024 {
                    return Err(unsupported(
                        "source",
                        "pivot result text exceeds the output budget",
                    ));
                }
            }
            cells.insert(
                Address::at(y as u32, (left + x) as u32)?,
                Action::set(Content::Value(value)),
            );
            Ok(())
        };
        let heading = |i: u32| Value::text(columns[i as usize].name.clone());
        let caption = |m: usize| Value::text(view.data[m].name.clone().unwrap_or_default());
        let total = s.grand_total_caption.as_deref().unwrap_or("Grand Total");
        for (i, f) in view.pages.iter().enumerate() {
            let y = anchor.row().get() as usize + i;
            put(y, 0, heading(f.fld))?;
            put(y, 1, Value::text("(All)"))?;
        }
        let y = top + dy - 1;
        if nr > 0 {
            if compact {
                put(y, 0, Value::text("Row Labels"))?;
            } else {
                for (i, f) in view.rows.iter().enumerate() {
                    put(y, i, heading(f.x))?;
                }
            }
        }
        if nc > 0 {
            if !multi && nr > 0 {
                put(top, 0, caption(0))?;
            }
            if compact {
                put(top, dx, Value::text("Column Labels"))?;
            } else {
                for (i, f) in view.cols.iter().enumerate() {
                    put(top, dx + i, heading(f.x))?;
                }
            }
        }
        if nc == 0 && multi {
            put(top, dx, Value::text("Values"))?;
        }
        if nr == 0 && !multi {
            put(y + usize::from(nc > 0), 0, caption(0))?;
        }
        let mut previous: &[u32] = &[];
        for (j, &id) in col_ids.iter().enumerate() {
            let x = dx + j * measures;
            let group = cols.path(id);
            if nc > 0 && id == 0 {
                if !multi {
                    put(top + 1, x, Value::text(total))?;
                }
            } else if group.len() < nc {
                let depth = group.len() - 1;
                let value =
                    &columns[view.cols[depth].x as usize].shared_items[group[depth] as usize];
                put(
                    top + 1 + depth,
                    x,
                    Value::text(format!("{} Total", value.as_string())),
                )?;
            } else {
                for (i, &v) in group.iter().enumerate() {
                    if previous.get(..=i) != Some(&group[..=i]) {
                        put(
                            top + 1 + i,
                            x,
                            label(&columns[view.cols[i].x as usize].shared_items[v as usize])?,
                        )?;
                    }
                }
            }
            if multi || (nc == 0 && nr > 0) {
                for m in 0..measures {
                    if nc > 0 && id == 0 {
                        put(
                            top + 1,
                            x + m,
                            Value::text(format!(
                                "Total {}",
                                view.data[m].name.as_deref().unwrap_or_default()
                            )),
                        )?;
                    } else {
                        put(y, x + m, caption(m))?;
                    }
                }
            }
            previous = group;
        }
        previous = &[];
        for (i, &id) in row_ids.iter().enumerate() {
            let y = top + dy + i;
            let group = rows.path(id);
            if nr > 0 && id == 0 {
                put(y, 0, Value::text(total))?;
            }
            for (d, &v) in group.iter().enumerate() {
                let item = &columns[view.rows[d].x as usize].shared_items[v as usize];
                if !outline && group.len() < nr && d + 1 == group.len() {
                    put(y, d, Value::text(format!("{} Total", item.as_string())))?;
                } else if previous.get(..=d) != Some(&group[..=d]) {
                    put(y, if compact { 0 } else { d }, label(item)?)?;
                }
            }
            previous = group;
            for j in 0..col_ids.len() {
                for (m, data) in view.data.iter().enumerate() {
                    let summary = &summaries[i * stride + j * measures + m];
                    let value = match summary.result(data.subtotal.as_str()) {
                        Datum::Number(n) => Value::Number(Number::new(n.to_string())?),
                        Datum::Error(e) => Value::Error(ErrorValue::parse(e)),
                        _ => continue,
                    };
                    put(y, dx + j * measures + m, value)?;
                }
            }
        }
        Ok(Self { area, cells, view })
    }
}
