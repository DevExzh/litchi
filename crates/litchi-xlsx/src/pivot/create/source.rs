//! Resolve a local worksheet source once and intern each column independently.

use std::collections::HashMap;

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
    // A date-formatted number keeps its serial for arithmetic, while its
    // cached member uses the ISO representation required by SpreadsheetML.
    pub serials: Vec<Vec<Option<f64>>>,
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
                                    serial = Some(n);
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
                    field.name = label;
                    if field.name.trim().is_empty()
                        || field.name.chars().any(char::is_control)
                        || field.name.encode_utf16().count() > 255
                        || headings.insert(key(&field.name), i as u32).is_some()
                    {
                        return Err(bad(
                            "source",
                            "pivot headings must be nonempty, unique and at most 255 characters",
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
