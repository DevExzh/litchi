//! Resolve a local worksheet source once and intern each column independently.

use std::cmp::Reverse;
use std::collections::{BinaryHeap, HashMap};

use super::{bad, unsupported};
use crate::cell::{Cell, Value};
use crate::pivot::cache::{CacheRecord, Definition, Field, Item, Records};
use crate::sheet::{equivalent, key};
use crate::{DateSystem, Rect, Result, Workbook, Worksheet};
use litchi_sheet::names::split_pivot_source_name;

pub(super) struct Source {
    pub sheet: Worksheet,
    pub area: Rect,
    pub cache: Definition,
    pub records: Records,
    pub headings: HashMap<Box<str>, u32>,
    // A date-formatted number keeps its serial and cell style for arithmetic
    // and labels, while its cached member uses the ISO representation
    // required by SpreadsheetML.
    pub serials: Vec<Vec<Option<(f64, u32)>>>,
}

#[inline(never)]
fn resolve(
    book: &Workbook,
    target: &Worksheet,
    text: &str,
) -> Result<(Worksheet, Rect, Option<String>)> {
    let missing = || bad("source", "expected a local range, table or defined name");
    if text.contains(['[', ']']) {
        return Err(missing());
    }
    let (qualifier, name) = split_pivot_source_name(text);
    let sheet = match qualifier.as_deref() {
        Some(s) => book.sheet(s)?.ok_or_else(missing)?,
        None => target.clone(),
    };
    if let Ok(area) = Rect::from_a1(&name) {
        return Ok((sheet, area, None));
    }
    if let Some((owner, part)) = book.table(&name)? {
        let table = part.table();
        if (qualifier.is_some() && sheet.position() != owner.position())
            || table.header_row_count == Some(0)
        {
            return Err(missing());
        }
        let range = table.range()?;
        let (end, col) = range.end();
        let area = Rect::new(
            range.start(),
            end.saturating_sub(table.totals_row_count.unwrap_or(0)),
            col,
        )
        .map_err(|_| missing())?;
        return Ok((owner, area, Some(table.display_name.clone())));
    }
    let defined = book
        .defined_names()
        .iter()
        .filter(|d| {
            equivalent(&d.name, &name)
                && d.local_sheet_id
                    .is_none_or(|id| id as usize == sheet.position())
        })
        .max_by_key(|d| d.local_sheet_id.is_some())
        .ok_or_else(missing)?;
    let reference = defined.reference.trim_start_matches('=');
    let (owner, range) = split_pivot_source_name(reference);
    let Some(owner) = owner.filter(|_| !reference.contains(['[', ']'])) else {
        return Err(unsupported(
            "source",
            "a named pivot source needs a local worksheet range",
        ));
    };
    let owner = book.sheet(owner.as_str())?.ok_or_else(missing)?;
    if defined.local_sheet_id.is_some() && sheet.position() != owner.position() {
        return Err(unsupported(
            "source",
            "a local name must refer to its own sheet",
        ));
    }
    let area = Rect::from_a1(&range)
        .map_err(|_| unsupported("source", "a named pivot source needs a single range"))?;
    Ok((owner, area, Some(defined.name.clone())))
}

impl Source {
    /// The members of a field in the order in which Excel lists them:
    /// numbers and dates, text without regard to case, false, true, errors
    /// and blanks.
    pub(super) fn sorted(&self, field: usize) -> Vec<u32> {
        // The bits of a float in the order of `f64::total_cmp`.
        let bits = |n: f64| {
            let bits = n.to_bits().cast_signed();
            bits ^ ((bits >> 63) & i64::MAX)
        };
        // A heap yields the order with far less code than another sort.
        let mut order = BinaryHeap::new();
        for (item, index) in self.cache.cache_fields[field]
            .shared_items
            .iter()
            .zip(0u32..)
        {
            let (rank, number, text) = match item {
                Item::Number(n) => (0, bits(*n), None),
                Item::DateTime(d) => match self.serials[field].get(index as usize) {
                    Some(Some((n, _))) => (0, bits(*n), None),
                    _ => (1, 0, Some(d)),
                },
                Item::String(s) => (2, 0, Some(s)),
                Item::Boolean(b) => (3, i64::from(*b), None),
                Item::Missing => (5, 0, None),
                _ => (4, 0, None),
            };
            let text = text.map_or_else(Box::default, |text| key(text));
            order.push(Reverse((rank, number, text, index)));
        }
        std::iter::from_fn(|| order.pop().map(|item| item.0.3)).collect()
    }

    pub(super) fn read(book: &Workbook, target: &Worksheet, text: &str) -> Result<Self> {
        let (sheet, area, name) = resolve(book, target, text)?;
        let width = area.columns() as usize;
        if area.rows() < 2 {
            return Err(bad(
                "source",
                "a pivot needs headings and at least one data row",
            ));
        }
        if (area.rows() as usize).saturating_mul(width) > 2_000_000 {
            return Err(unsupported(
                "source",
                "pivot source exceeds two million cells",
            ));
        }
        // Excel qualifies local names and direct ranges. Global names and
        // tables are identified by name alone.
        let qualified = name.as_ref().is_none_or(|name| {
            book.defined_names().iter().any(|d| {
                d.local_sheet_id == Some(sheet.position() as u32) && equivalent(&d.name, name)
            })
        });
        let mut cache = Definition {
            id: Some("rId1".into()),
            source_worksheet: qualified.then(|| sheet.name().to_owned()),
            source_ref: name.is_none().then(|| area.a1()),
            source_name: name,
            record_count: Some(area.rows() - 1),
            background_query: false,

            ..Definition::default()
        };
        cache.cache_fields.resize_with(width, Field::default);
        let mut records = Records::default();
        let mut serials = vec![Vec::new(); width];
        let mut dictionaries = vec![HashMap::new(); width];
        let mut cells = sheet.cells(area)?.peekable();
        let mut headings = HashMap::new();
        let mut bytes = 0;
        for row in area.start().row().get()..area.end().0 {
            let mut record = CacheRecord {
                values: Vec::with_capacity(width),
            };
            for (i, field) in cache.cache_fields.iter_mut().enumerate() {
                let next = cells.next_if(|(at, _)| {
                    at.row().get() == row
                        && at.column().get() == area.start().column().get() + i as u32
                });
                let mut item = Item::Missing;
                let mut serial = None;
                if let Some((at, cell)) = next {
                    let value = match cell {
                        Cell::Empty => None,
                        Cell::Value(v) => Some(v),
                        Cell::Formula(f) if f.cached().is_some() => {
                            f.cached().map(crate::formula::Cache::value)
                        },
                        _ => {
                            return Err(unsupported(
                                "source",
                                "pivot sources require stored cell values",
                            ));
                        },
                    };
                    item = match value {
                        Some(Value::Text(s)) if !s.as_str().is_empty() => {
                            Item::String(s.as_str().into())
                        },
                        Some(Value::Bool(b)) => Item::Boolean(*b),
                        Some(Value::Error(e)) => Item::Error(e.as_str().into()),
                        Some(Value::Date(d)) => Item::DateTime(d.as_str().into()),
                        Some(Value::Number(n)) => {
                            let n = n
                                .as_f64()
                                .ok_or_else(|| bad("source", "invalid pivot number"))?;
                            let mut item = Item::Number(n);
                            if let Some(style) = sheet.style(at)? {
                                let format = style.format()?;
                                let number = format.number_format();
                                field.num_fmt_id.get_or_insert(
                                    crate::style::cell_format::raw::number_format_id(&number),
                                );
                                if number.is_date_time() {
                                    let date = litchi_sheet::number_format::display(
                                        &litchi_core::sheet::CellValue::Float(n),
                                        r#"yyyy-mm-dd"T"hh:mm:ss"#,
                                        book.date_system() == DateSystem::Excel1904,
                                    )
                                    .to_string();
                                    crate::cell::Date::new(date.clone())?;
                                    serial = Some((n, style.raw()));
                                    item = Item::DateTime(date);
                                }
                            }
                            item
                        },
                        _ => Item::Missing,
                    };
                }
                let mut label = item.as_string();
                if row == area.start().row().get() {
                    // Excel numbers repeated headings from the second one on.
                    field.name.clone_from(&label);
                    let mut suffix = 1;
                    while *headings.entry(key(&field.name)).or_insert(i as u32) != i as u32 {
                        suffix += 1;
                        field.name = format!("{label}{suffix}");
                    }
                    if field.name.trim().is_empty()
                        || field.name.chars().any(char::is_control)
                        || field.name.encode_utf16().count() > 255
                    {
                        return Err(bad(
                            "source",
                            "pivot headings must be nonempty and at most 255 characters",
                        ));
                    }
                    continue;
                }
                let kind = match item {
                    Item::Missing => 'm',
                    Item::String(_) => 's',
                    Item::Number(_) => 'n',
                    Item::Boolean(_) => 'b',
                    Item::DateTime(_) => 'd',
                    Item::Error(_) => 'e',
                    Item::Index(_) => unreachable!(),
                };
                label.push(kind);
                let id = *dictionaries[i].entry(key(&label)).or_insert_with(|| {
                    let index = field.shared_items.len() as u32;
                    bytes += label.len();
                    if serial.is_some() {
                        serials[i].resize(index as usize + 1, None);
                        serials[i][index as usize] = serial;
                    }
                    field.shared_items.push(item);
                    index
                });
                if bytes > 32 * 1024 * 1024 {
                    return Err(unsupported(
                        "source",
                        "pivot member text exceeds the cache budget",
                    ));
                }
                record.values.push(Item::Index(id));
            }
            if !record.values.is_empty() {
                records.records.push(record);
            }
        }
        Ok(Self {
            sheet,
            area,
            cache,
            records,
            headings,
            serials,
        })
    }
}
