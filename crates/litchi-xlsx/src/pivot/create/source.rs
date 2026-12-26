//! Resolve a local worksheet source once and intern each column independently.

use std::cmp::Reverse;
use std::collections::{BinaryHeap, HashMap};

use super::{bad, selection::Order, unsupported};
use crate::cell::{Cell, Value};
use crate::pivot::cache::{CacheRecord, Definition, Field, Item, Records};
use crate::pivot::fields::Subtotal;
use crate::sheet::{equivalent, key};
use crate::{DateSystem, Rect, Result, Style, Workbook, Worksheet};
use litchi_sheet::names::split_pivot_source_name;

pub(in crate::pivot) struct Source {
    pub sheet: Worksheet,
    pub area: Rect,
    pub cache: Definition,
    pub records: Records,
    // Columns by folded field name.
    pub headings: HashMap<Box<str>, u32>,
    // A date-formatted number keeps its serial and cell style for arithmetic
    // and labels, while its cached member uses the ISO representation
    // required by SpreadsheetML.
    pub serials: Vec<Vec<Option<(f64, Style)>>>,
    // A subtotal caption uses the field format across numeric and date members.
    pub date_formats: Vec<Option<Style>>,
    // The date-formatted number of each record. Numbers within one second
    // share a member but not their value. A cell without one holds NaN.
    pub numbers: Vec<Vec<f64>>,
    // Columns with date-formatted numbers between two whole seconds.
    fractional: Vec<bool>,
    // Columns holding a formula without a saved result or an unknown cell.
    pub unusable: Vec<bool>,
    pub date_1904: bool,
}

/// A number as its cell displays it.
pub(super) fn shown(style: &Style, number: f64, date_1904: bool) -> Result<String> {
    let format = style.format()?;
    Ok(litchi_sheet::number_format::display(
        &litchi_core::sheet::CellValue::Float(number),
        format.number_format().code().unwrap_or("General"),
        date_1904,
    )
    .to_string())
}

/// The key under which a cache holds a member. Text that differs only in case
/// is one member, but a number and its digits are two.
#[inline(never)]
pub(in crate::pivot) fn identity(item: &Item) -> Box<str> {
    let mut label = item.as_string();
    label.push(match item {
        Item::Missing => 'm',
        Item::String(_) => 's',
        Item::Number(_) => 'n',
        Item::Boolean(_) => 'b',
        Item::DateTime(_) => 'd',
        Item::Error(_) => 'e',
        Item::Index(_) => 'x',
    });
    key(&label)
}

/// The date and time Excel saves in a cache for a date-formatted number.
/// Excel counts from 30 December 1899, also below serial 60, where the
/// displayed date is one day later. Numbers outside the calendar have none.
fn date_text(serial: f64, date_1904: bool) -> Option<String> {
    // Days from 1 March of the year 0 to the first day of the system.
    let epoch = if date_1904 { 695_361 } else { 693_899 };
    let limit = if date_1904 { 2_957_004.0 } else { 2_958_466.0 };
    let seconds = (serial * 86_400.0).round();
    if !(0.0..limit * 86_400.0).contains(&seconds) {
        return None;
    }
    let seconds = seconds as u64;
    let days = seconds / 86_400 + epoch;
    // Years start in March, so that a leap day ends its year.
    let (era, day) = (days / 146_097, days % 146_097);
    let year = (day - day / 1_460 + day / 36_524 - day / 146_096) / 365;
    let day = day - (365 * year + year / 4 - year / 100);
    let month = (5 * day + 2) / 153;
    let date = day - (153 * month + 2) / 5 + 1;
    let (month, next) = if month < 10 {
        (month + 3, 0)
    } else {
        (month - 9, 1)
    };
    let year = era * 400 + year + next;
    let (hour, minute, second) = (seconds / 3_600 % 24, seconds / 60 % 60, seconds % 60);
    Some(format!(
        "{year:04}-{month:02}-{date:02}T{hour:02}:{minute:02}:{second:02}"
    ))
}

#[inline(never)]
fn resolve(
    book: &Workbook,
    target: &Worksheet,
    text: &str,
) -> Result<(Worksheet, Rect, Option<String>)> {
    let missing = || bad("source", "expected a local range, table or defined name");
    // The whole of a table is what a pivot reads anyway.
    let (text, whole) = match text.split_at_checked(text.len().saturating_sub(6)) {
        Some((table, area)) if area.eq_ignore_ascii_case("[#all]") => (table, true),
        _ => (text, false),
    };
    if text.contains(['[', ']']) {
        return Err(missing());
    }
    let (qualifier, name) = split_pivot_source_name(text);
    let name = name.trim();
    let sheet = match qualifier.as_deref() {
        Some(s) => match book.sheet(s)? {
            Some(sheet) => sheet,
            None => book.sheet(s.trim())?.ok_or_else(missing)?,
        },
        None => target.clone(),
    };
    if !whole && let Ok(area) = Rect::from_a1(name) {
        return Ok((sheet, area, None));
    }
    if let Some((owner, part)) = book.table(name)? {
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
            equivalent(&d.name, name)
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
    let owner = book
        .sheet(owner.as_str())?
        .ok_or_else(|| unsupported("source", "a named pivot source needs a single range"))?;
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
    /// Automatic sorting puts calendar items after errors. Manual pivot
    /// items still compare numeric dates with other worksheet numbers.
    pub(super) fn sorted(&self, field: usize, sort: Order, scores: &[f64]) -> Vec<u32> {
        // The bits of a float in the order of `f64::total_cmp`.
        let bits = |n: f64| {
            let bits = n.to_bits().cast_signed();
            bits ^ ((bits >> 63) & i64::MAX)
        };
        // A heap yields the order with far less code than another sort.
        let automatic = sort != Order::Manual;
        let mut order = BinaryHeap::new();
        for (item, index) in self.cache.cache_fields[field]
            .shared_items
            .iter()
            .zip(0u32..)
        {
            let (rank, number, text) = match item {
                Item::Number(n) => (0, bits(*n), None),
                Item::DateTime(d) if automatic => (5, 0, Some(d)),
                Item::DateTime(d) => match self.serials[field].get(index as usize) {
                    Some(Some((n, _))) => (0, bits(*n), None),
                    _ => (1, 0, Some(d)),
                },
                Item::String(s) => (2, 0, Some(s)),
                Item::Boolean(b) => (3, i64::from(*b), None),
                Item::Missing => (6, 0, None),
                // Excel compares the built-in errors by descending error code.
                Item::Error(e) if automatic => {
                    let code = litchi_sheet::formula::ErrorValue::from_text(e)
                        .map_or(0, litchi_sheet::formula::ErrorValue::code);
                    (4, -i64::from(code), None)
                },
                _ => (4, 0, None),
            };
            let number = match item {
                Item::String(s) if automatic && sort.custom() => super::selection::calendar(s),
                _ => number,
            };
            let score = scores.get(index as usize).map_or(0, |n| bits(*n));
            let text = text.map_or_else(Box::default, |text| key(text));
            order.push(Reverse((score, rank, number, text, index)));
        }
        std::iter::from_fn(|| order.pop().map(|item| item.0.4)).collect()
    }

    /// The column of a field named by its heading, with or without the blanks
    /// around it, or by its zero-based number.
    pub(super) fn locate(&self, name: &str) -> Option<usize> {
        let columns = &self.cache.cache_fields;
        let exact = |name| self.headings.get(&key(name)).map(|&i| i as usize);
        exact(name)
            .or_else(|| exact(name.trim()))
            .or_else(|| {
                let name = key(name.trim());
                columns.iter().position(|c| key(c.name.trim()) == name)
            })
            .or_else(|| name.trim().parse().ok().filter(|&i| i < columns.len()))
    }

    /// Read the source for a pivot with the given measures.
    ///
    /// Excel saves dates to the second, which suits labels but not
    /// arithmetic. Fractions of a second in a measured column are kept by
    /// storing its dates as plain numbers.
    pub(in crate::pivot) fn read(
        book: &Workbook,
        target: &Worksheet,
        text: &str,
        values: &[(String, Subtotal)],
    ) -> Result<Self> {
        let source = Self::scan(book, target, text, &[])?;
        let plain: Vec<_> = values
            .iter()
            .filter_map(|(name, _)| source.locate(name))
            .filter(|&i| source.fractional[i])
            .collect();
        if plain.is_empty() {
            return Ok(source);
        }
        Self::scan(book, target, text, &plain)
    }

    #[inline(never)]
    fn scan(book: &Workbook, target: &Worksheet, text: &str, plain: &[usize]) -> Result<Self> {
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
        let mut date_formats = vec![None; width];
        let mut serials = Vec::new();
        serials.resize_with(width, Vec::new);
        let mut numbers = Vec::new();
        numbers.resize_with(width, Vec::new);
        let mut fractional = vec![false; width];
        let mut unusable = vec![false; width];
        let date_1904 = book.date_system() == DateSystem::Excel1904;
        let mut dictionaries = Vec::new();
        dictionaries.resize_with(width, HashMap::new);
        let mut cells = sheet.cells(area)?.peekable();
        let mut headings = HashMap::new();
        let mut bytes = 0;
        for row in area.start().row().get()..area.end().0 {
            let heading = row == area.start().row().get();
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
                            unusable[i] = true;
                            None
                        },
                    };
                    item = match value {
                        Some(Value::Text(s)) if !s.as_str().is_empty() => {
                            Item::String(s.as_str().into())
                        },
                        Some(Value::Bool(b)) => Item::Boolean(*b),
                        Some(Value::Error(e)) => Item::Error(e.as_str().into()),
                        Some(Value::Date(d)) => {
                            let time = if d.contains('T') { "" } else { "T00:00:00" };
                            Item::DateTime(format!("{}{time}", d.as_str()))
                        },
                        Some(Value::Number(n)) => {
                            let n = n.as_f64().unwrap_or_else(|| {
                                unusable[i] = true;
                                0.0
                            });
                            let style = sheet.style(at)?;
                            if heading {
                                // A field is named as its heading is displayed.
                                match &style {
                                    Some(style) => Item::String(shown(style, n, date_1904)?),
                                    None => Item::Number(n),
                                }
                            } else {
                                let mut date = None;
                                if let Some(style) = style {
                                    let format = style.format()?;
                                    let number = format.number_format();
                                    if field.num_fmt_id.is_none() && number.is_date_time() {
                                        date_formats[i] = Some(style.clone());
                                    }
                                    field.num_fmt_id.get_or_insert(
                                        crate::style::cell_format::raw::number_format_id(&number),
                                    );
                                    if number.is_date_time() {
                                        date = date_text(n, date_1904);
                                        serial = date.is_some().then_some((n, style));
                                        // Less is within the precision of a serial.
                                        let seconds = n * 86_400.0;
                                        fractional[i] |= date.is_some()
                                            && (seconds - seconds.round()).abs() > 1e-4;
                                        if plain.contains(&i) {
                                            date = None;
                                        }
                                    }
                                }
                                date.map_or(Item::Number(n), Item::DateTime)
                            }
                        },
                        _ => Item::Missing,
                    };
                }
                if heading {
                    let label = item.as_string();
                    if unusable[i] {
                        return Err(unsupported("source", "a pivot heading has no saved value"));
                    }
                    // Excel numbers repeated headings from the second one on.
                    field.name.clone_from(&label);
                    let mut suffix = 1;
                    while *headings.entry(key(&field.name)).or_insert(i as u32) != i as u32 {
                        suffix += 1;
                        field.name = format!("{label}{suffix}");
                    }
                    if label.trim().is_empty() || field.name.encode_utf16().count() > 255 {
                        return Err(bad(
                            "source",
                            "pivot headings must be nonempty and at most 255 characters",
                        ));
                    }
                    continue;
                }
                if matches!(item, Item::DateTime(_))
                    && let Some((number, _)) = &serial
                {
                    numbers[i].resize(records.records.len(), f64::NAN);
                    numbers[i].push(*number);
                }
                let label = identity(&item);
                let length = label.len();
                let id = *dictionaries[i].entry(label).or_insert_with(|| {
                    let index = field.shared_items.len() as u32;
                    bytes += length;
                    if serial.is_some() {
                        serials[i].resize_with(index as usize + 1, || None);
                        serials[i][index as usize] = serial.take();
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
            date_formats,
            numbers,
            fractional,
            unusable,
            date_1904,
        })
    }
}

#[cfg(test)]
mod tests {
    use super::date_text;

    #[test]
    fn serials_become_the_dates_excel_saves() {
        for (serial, date_1904, expected) in [
            (0.0, false, Some("1899-12-30T00:00:00")),
            (0.25, false, Some("1899-12-30T06:00:00")),
            (59.0, false, Some("1900-02-27T00:00:00")),
            (60.0, false, Some("1900-02-28T00:00:00")),
            (61.0, false, Some("1900-03-01T00:00:00")),
            (36_585.0, false, Some("2000-02-29T00:00:00")),
            (45_291.999_994, false, Some("2023-12-31T23:59:59")),
            (2_958_465.0, false, Some("9999-12-31T00:00:00")),
            (2_958_466.0, false, None),
            (-1.0, false, None),
            (0.0, true, Some("1904-01-01T00:00:00")),
            (43_738.0, true, Some("2023-10-01T00:00:00")),
            (2_957_003.0, true, Some("9999-12-31T00:00:00")),
            (2_957_004.0, true, None),
        ] {
            assert_eq!(date_text(serial, date_1904).as_deref(), expected);
        }
    }
}
