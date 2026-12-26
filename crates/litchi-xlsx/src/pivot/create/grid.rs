//! Generate saved result cells and the corresponding axis records together.

use std::collections::BTreeMap;

use super::calculate::{Axis, Datum, Summary};
use super::keep::Keep;
use super::source::shown;
use super::view::{View, items};
use super::{Create, Source, bad, unsupported};
use crate::cell::{Content, ErrorValue, Number, Value};
use crate::pivot::{
    Layout,
    cache::Item,
    fields::{AxisField, Subtotal},
    styles::Location,
};
use crate::raw::worksheet::edit::Action;
use crate::{Address, Rect, Result};

pub(in crate::pivot) struct Grid {
    /// The report filters, if any, and the table below them.
    pub areas: Vec<Rect>,
    pub cells: BTreeMap<Address, Action>,
    pub view: View,
    pub merges: Vec<Rect>,
}

pub(super) fn datum<'a>(
    source: &'a Source,
    line: usize,
    data: &crate::pivot::fields::DataField,
) -> Result<Datum<'a>> {
    let row = &source.records.records[line].values;
    let columns = &source.cache.cache_fields;
    let field = data.fld as usize;
    let index = member(row, data.fld) as usize;
    let item = &columns[field].shared_items[index];
    Ok(match item {
        Item::Missing => Datum::Missing,
        Item::Number(n) => Datum::Number(*n),
        Item::DateTime(_) => match source.numbers[field].get(line) {
            Some(n) if !n.is_nan() => Datum::Number(*n),
            _ if matches!(data.subtotal, Subtotal::Count | Subtotal::CountNums) => {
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
    })
}

pub(super) fn member(row: &[Item], field: u32) -> u32 {
    let Item::Index(index) = row[field as usize] else {
        unreachable!("all source fields are interned")
    };
    index
}

fn key(row: &[Item], fields: &[AxisField], ranks: &[Vec<u32>], out: &mut Vec<u32>) {
    out.clear();
    for field in fields {
        out.push(ranks[field.x as usize][member(row, field.x) as usize]);
    }
}

/// The label of an axis member. A date keeps the number and the style of its
/// source cell, so that it is displayed the same way. Logical values and
/// errors are text in Excel's labels too.
fn label(source: &Source, field: u32, index: usize) -> Result<(Value, Option<u32>)> {
    let field = field as usize;
    if let Some(Some((serial, style))) = source.serials[field].get(index) {
        let number = Number::new(serial.to_string())?;
        return Ok((Value::Number(number), Some(style.raw())));
    }
    let value = match &source.cache.cache_fields[field].shared_items[index] {
        Item::Missing => Value::text("(blank)"),
        Item::Number(n) => Value::Number(Number::new(n.to_string())?),
        Item::DateTime(d) => Value::date(d.clone())?,
        item => Value::text(item.as_string()),
    };
    Ok((value, None))
}

/// The caption of a subtotal: the member followed by `Total` or its measure.
fn total_label(source: &Source, field: u32, index: usize, suffix: &str) -> Result<Value> {
    let field = field as usize;
    let item = &source.cache.cache_fields[field].shared_items[index];
    let name = if let Some(Some((serial, style))) = source.serials[field].get(index) {
        if source.cache.cache_fields[field].num_fmt_id == Some(0) {
            litchi_sheet::number_format::display(
                &litchi_core::sheet::CellValue::Float(*serial),
                "m/d/yyyy",
                source.date_1904,
            )
            .to_string()
        } else {
            shown(style, *serial, source.date_1904)?
        }
    } else if let (Item::Number(n), Some(style)) = (item, &source.date_formats[field]) {
        shown(style, *n, source.date_1904)?
    } else if matches!(item, Item::Missing) {
        "(blank)".into()
    } else {
        item.as_string()
    };
    let name = name.trim_end_matches("T00:00:00");
    Ok(Value::text(format!("{name} {suffix}")))
}

/// The result cells, addressed by worksheet row and by column of the report.
struct Output {
    left: usize,
    bytes: usize,
    cells: BTreeMap<Address, Action>,
}

impl Output {
    #[inline(never)]
    fn put(&mut self, y: usize, x: usize, value: Value) -> Result<()> {
        self.put_styled(y, x, (value, None))
    }

    #[inline(never)]
    fn put_styled(
        &mut self,
        y: usize,
        x: usize,
        (value, style): (Value, Option<u32>),
    ) -> Result<()> {
        if let Value::Text(t) = &value {
            self.bytes += t.as_str().len();
            if self.bytes > 32 * 1024 * 1024 {
                return Err(unsupported(
                    "source",
                    "pivot result text exceeds the output budget",
                ));
            }
        }
        let mut action = Action::set(Content::Value(value));
        if let Some(style) = style {
            action.merge(Action::style(style));
        }
        let at = Address::at(y as u32, (self.left + x) as u32)?;
        self.cells.insert(at, action);
        Ok(())
    }
}

impl Grid {
    pub(in crate::pivot) fn build(
        source: &Source,
        request: &Create,
        keep: &Keep,
        anchor: Address,
    ) -> Result<Self> {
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
        let mut view = View::bind(source, request, layout, keep)?;
        let nr = view.rows.len();
        let nc = view.cols.len();
        let np = view.pages.len();
        if s.blank_rows == Some(true) {
            let row = view
                .rows
                .first()
                .ok_or_else(|| unsupported("blankRows", "blank rows need a row field"))?;
            view.fields[row.x as usize].insert_blank_row = Some(true);
        }
        if s.repeat_labels == Some(true) && nr + nc == 0 {
            return Err(unsupported(
                "repeatLabels",
                "repeated labels need an axis field",
            ));
        }
        let measures = view.data.len();
        let multi = measures > 1;
        // A hidden grand total is still the denominator of a percentage.
        let totals = request
            .displays
            .iter()
            .any(|mode| *mode != crate::pivot::Display::Normal && !mode.relative());
        let mut rows = Axis::new(
            totals || s.row_grand_totals.unwrap_or(true),
            view.subtotals(&view.rows),
        );
        let mut cols = Axis::new(
            totals || s.col_grand_totals.unwrap_or(true),
            view.subtotals(&view.cols),
        );
        let records = &source.records.records;
        if ((nr + 1) * (nc + 1) * measures).saturating_mul(records.len()) > 16_000_000
            || (nr * nr + nc * nc).saturating_mul(records.len()) > 32_000_000
        {
            return Err(unsupported("values", "too many pivot group combinations"));
        }
        let visible = super::selection::apply(&request.selection, source, &mut view)?;
        use super::selection::Inclusion;
        let include = |i: usize| visible.get(i).copied().unwrap_or(Inclusion::Both);
        let mut path = Vec::new();
        for (line, record) in records.iter().enumerate() {
            match include(line) {
                Inclusion::Neither => continue,
                Inclusion::Both => {
                    key(&record.values, &view.rows, &view.ranks, &mut path);
                    rows.include(&path);
                },
                Inclusion::Columns => {},
            }
            key(&record.values, &view.cols, &view.ranks, &mut path);
            cols.include(&path);
        }
        let mut row_ids = rows.order(outline);
        let mut col_ids = cols.order(false);
        let count = row_ids.len();
        let stride = col_ids.len() * measures;
        if nr > 0 && s.row_grand_totals == Some(false) && row_ids.last() == Some(&0) {
            row_ids.pop();
        }
        if nc > 0 && s.col_grand_totals == Some(false) && col_ids.last() == Some(&0) {
            col_ids.pop();
        }
        let left = anchor.column().get() as usize;
        let top = anchor.row().get() as usize + np + usize::from(np > 0);
        // Without row fields, only the caption of a single measure stands
        // before the figures.
        let dx = if nr == 0 && (multi || nc == 0) {
            0
        } else if compact {
            1
        } else {
            nr.max(1)
        };
        // The heading of several measures without column fields can be hidden.
        let headless = keep.headless && multi && nc == 0;
        let dy = 1 + nc + usize::from(multi && !headless);
        // Keep room for the heading even when the last column total is hidden.
        let width = dx + (col_ids.len() * measures).max(1);
        let blank_after = |i: usize| {
            nr > 1
                && s.blank_rows == Some(true)
                && row_ids[i] != 0
                && row_ids.get(i + 1).and_then(|&id| rows.path(id).first())
                    != rows.path(row_ids[i]).first()
        };
        let blanks = (0..row_ids.len()).filter(|&i| blank_after(i)).count();
        let height = dy + row_ids.len() + blanks;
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
        let mut areas = vec![location];
        if np > 0 {
            let (row, left) = (anchor.row().get(), left as u32);
            areas.push(Rect::at(row, left, row + np as u32, left + 2)?);
        }
        view.location = Location {
            reference: location.a1(),
            first_header_row: u32::from(!headless),
            first_data_row: dy as u32,
            first_data_col: dx as u32,
            row_page_count: (np > 0).then_some(np as u32),
            col_page_count: (np > 0).then_some(1),
        };
        view.row_items = items(&rows, &row_ids, nr, outline, 1);
        if blanks > 0 {
            let mut items = Vec::with_capacity(row_ids.len() + blanks);
            for (i, item) in view.row_items.drain(..).enumerate() {
                items.push(item);
                if blank_after(i) {
                    items.push(crate::pivot::fields::AxisItem {
                        item_type: crate::pivot::ItemType::Blank,
                        x: vec![rows.path(row_ids[i])[0]],
                        ..Default::default()
                    });
                }
            }
            view.row_items = items;
        }
        view.col_items = items(&cols, &col_ids, nc, false, measures);
        let columns = &source.cache.cache_fields;
        let mut summaries = vec![Summary::default(); count * stride];
        let (mut r, mut c) = (Vec::new(), Vec::new());
        for (line, record) in records.iter().enumerate() {
            if include(line) != Inclusion::Both {
                continue;
            }
            let row = &record.values;
            key(row, &view.rows, &view.ranks, &mut path);
            rows.contributors(&path, &mut r);
            key(row, &view.cols, &view.ranks, &mut path);
            cols.contributors(&path, &mut c);
            for (m, data) in view.data.iter().enumerate() {
                let value = datum(source, line, data)?;
                let place = r.last().zip(c.last()).map_or(0, |(i, j)| i * stride + j);
                for &i in &r {
                    for &j in &c {
                        summaries[i * stride + j * measures + m].add(place, value);
                    }
                }
            }
        }
        // Excel's totals show errors, unless the report counts and no more.
        let counts = view
            .data
            .iter()
            .all(|data| matches!(data.subtotal, Subtotal::Count | Subtotal::CountNums));
        // Beside one of these functions Excel leaves rows without numbers out
        // of the totals where a row total meets a column total.
        let sparse = view.data.iter().any(|data| {
            matches!(
                data.subtotal,
                Subtotal::Min | Subtotal::Max | Subtotal::Product
            )
        });
        for (i, &row) in row_ids.iter().enumerate() {
            if !sparse || rows.path(row).len() < nr {
                continue;
            }
            rows.contributors(rows.path(row), &mut r);
            for (j, &col) in col_ids.iter().enumerate() {
                if cols.path(col).len() == nc {
                    continue;
                }
                for at in j * measures..(j + 1) * measures {
                    let Some(count) = summaries[i * stride + at].wordy() else {
                        continue;
                    };
                    for &total in r.iter().filter(|&&total| total != i) {
                        summaries[total * stride + at].leave_out(count);
                    }
                }
            }
        }
        let mut cells = Output {
            left,
            bytes: 0,
            cells: BTreeMap::new(),
        };
        let heading = |i: u32| {
            let name = view.fields[i as usize].name.as_ref();
            Value::text(name.unwrap_or(&columns[i as usize].name).clone())
        };
        let text = |kept: &Option<String>, usual| Value::text(kept.as_deref().unwrap_or(usual));
        let [row_head, col_head, page_head, select_head] = keep.heads;
        let caption = |m: usize| Value::text(view.data[m].name.clone().unwrap_or_default());
        let total = s.grand_total_caption.as_deref().unwrap_or("Grand Total");
        for (i, f) in view.pages.iter().enumerate() {
            let y = anchor.row().get() as usize + i;
            cells.put_styled(y, 0, (heading(f.fld), page_head))?;
            cells.put_styled(y, 1, (text(&keep.all, "(All)"), select_head))?;
        }
        let y = top + dy - 1;
        if nr > 0 {
            if compact {
                cells.put_styled(y, 0, (text(&keep.row_caption, "Row Labels"), row_head))?;
            } else {
                for (i, f) in view.rows.iter().enumerate() {
                    cells.put_styled(y, i, (heading(f.x), row_head))?;
                }
            }
        }
        if nc > 0 {
            if !multi && nr > 0 {
                cells.put(top, 0, caption(0))?;
            }
            if compact {
                cells.put_styled(
                    top,
                    dx,
                    (text(&keep.col_caption, "Column Labels"), col_head),
                )?;
            } else {
                for (i, f) in view.cols.iter().enumerate() {
                    cells.put_styled(top, dx + i, (heading(f.x), col_head))?;
                }
            }
        }
        // The measures are a field of their own after the column fields.
        if multi && !headless && (nc == 0 || !compact) && dx + nc < width {
            let value = text(&keep.data_caption, "Values");
            cells.put_styled(top, dx + nc, (value, col_head))?;
        }
        if nr == 0 && !multi {
            cells.put(y + usize::from(nc > 0), 0, caption(0))?;
        }
        let mut previous: &[u32] = &[];
        for (j, &id) in col_ids.iter().enumerate() {
            let x = dx + j * measures;
            let group = cols.path(id);
            if nc > 0 && id == 0 {
                if !multi {
                    cells.put(top + 1, x, Value::text(total))?;
                }
            } else if group.len() < nc {
                let depth = group.len() - 1;
                let field = view.cols[depth].x;
                let member = view.member(field, group[depth]);
                // Several measures each name their total in the member's row.
                for (m, data) in view.data.iter().enumerate() {
                    let name = data.name.as_deref().filter(|_| multi).unwrap_or("Total");
                    let value = total_label(source, field, member, name)?;
                    cells.put(top + 1 + depth, x + m, value)?;
                }
            } else {
                for (i, &v) in group.iter().enumerate() {
                    let repeat = i == 0 && s.repeat_labels == Some(true);
                    if repeat || previous.get(..=i) != Some(&group[..=i]) {
                        let field = view.cols[i].x;
                        for offset in 0..if repeat { measures } else { 1 } {
                            let value = label(source, field, view.member(field, v))?;
                            cells.put_styled(top + 1 + i, x + offset, value)?;
                        }
                    }
                }
            }
            if multi || (nc == 0 && nr > 0) {
                for m in 0..measures {
                    if nc > 0 && id == 0 {
                        cells.put(
                            top + 1,
                            x + m,
                            Value::text(format!(
                                "Total {}",
                                view.data[m].name.as_deref().unwrap_or_default()
                            )),
                        )?;
                    } else if group.len() == nc {
                        cells.put(y, x + m, caption(m))?;
                    }
                }
            }
            previous = group;
        }
        previous = &[];
        let names: Vec<_> = (view.rows.iter())
            .map(|f| crate::sheet::key(&columns[f.x as usize].name))
            .collect();
        let plain = keep.label(0, "", None);
        let values = super::display::Values {
            cells: &summaries,
            base_hidden: row_ids
                .first()
                .and_then(|&id| rows.path(id).first())
                .is_some_and(|&member| member != 0),
            stride,
            measures,
            counts,
        };
        let mut skipped = 0;
        let mut merges = Vec::new();
        let mut starts = vec![0; nr];
        let mut running = vec![Datum::Missing; stride];
        for (i, &id) in row_ids.iter().enumerate() {
            let y = top + dy + i + skipped;
            skipped += usize::from(blank_after(i));
            let group = rows.path(id);
            if nr > 0 && id == 0 {
                cells.put_styled(y, 0, (Value::text(total), plain))?;
            }
            for (d, &v) in group.iter().enumerate() {
                if !outline && s.merge_labels == Some(true) && d + 1 < group.len() {
                    if previous.get(..=d) != Some(&group[..=d]) {
                        starts[d] = y;
                    }
                    let next = row_ids.get(i + 1).map_or(&[][..], |&id| rows.path(id));
                    if y > starts[d] && (next.len() <= d + 1 || next[..=d] != group[..=d]) {
                        let column = (left + d) as u32;
                        merges.push(Rect::at(
                            starts[d] as u32,
                            column,
                            y as u32 + 1,
                            column + 1,
                        )?);
                    }
                }
                let field = view.rows[d].x;
                let member = view.member(field, v);
                if !outline && group.len() < nr && d + 1 == group.len() {
                    cells.put(y, d, total_label(source, field, member, "Total")?)?;
                } else if previous.get(..=d) != Some(&group[..=d])
                    || (d == 0 && !compact && s.repeat_labels == Some(true))
                {
                    let (value, style) = label(source, field, member)?;
                    let style = keep.label(d, &names[d], style);
                    cells.put_styled(y, if compact { 0 } else { d }, (value, style))?;
                }
            }
            previous = group;
            // Outline headings with subtotals disabled have no data cells.
            if id != 0
                && group.len() < nr
                && !view.fields[view.rows[group.len() - 1].x as usize].default_subtotal
            {
                continue;
            }
            for (j, &col) in col_ids.iter().enumerate() {
                let total = !counts && (group.len() < nr || cols.path(col).len() < nc);
                for (m, data) in view.data.iter().enumerate() {
                    let k = j * measures + m;
                    let mode = request.displays.get(m).copied().unwrap_or_default();
                    let value = match values.display(
                        i * stride + k,
                        mode,
                        data.subtotal.as_str(),
                        total,
                        id == 0,
                        &mut running[k],
                    ) {
                        Datum::Number(n) if !n.is_finite() => {
                            Value::Error(ErrorValue::parse("#NUM!"))
                        },
                        Datum::Number(n) => Value::Number(Number::new(if n == 0.0 {
                            "0".to_owned()
                        } else {
                            n.to_string()
                        })?),
                        Datum::Error(e) => Value::Error(ErrorValue::parse(e)),
                        _ => continue,
                    };
                    cells.put_styled(y, dx + j * measures + m, (value, view.styles[m]))?;
                }
            }
        }
        Ok(Self {
            areas,
            merges,
            cells: cells.cells,
            view,
        })
    }
}
