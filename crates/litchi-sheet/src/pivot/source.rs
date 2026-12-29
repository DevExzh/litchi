//! Intern each column of a local worksheet source independently.
use super::{
    Order, Result, bad,
    cache::{CacheRecord, Definition, Field, Item, Records},
    fields::Subtotal,
    unsupported,
};
use crate::Rect;
use std::cmp::Reverse;
use std::collections::{BinaryHeap, HashMap};
/// A validated set of interned columns and their source records.
/// The member ranks, date serials and cache indexes share one ordering.
pub struct Source {
    pub sheet: usize,
    pub area: Rect,
    pub(super) cache: Definition,
    pub(super) records: Records,
    // Columns by folded field name.
    pub(super) headings: HashMap<Box<str>, u32>,
    // A date-formatted number keeps its serial and cell style for arithmetic
    // and labels, while its cached member uses the ISO representation
    // required by SpreadsheetML.
    pub(super) serials: Vec<Vec<Option<(f64, u32)>>>,
    // A subtotal caption uses the field format across numeric and date members.
    date_formats: Vec<Option<u32>>,
    // The date-formatted number of each record. Numbers within one second
    // share a member but not their value. A cell without one holds NaN.
    pub(super) numbers: Vec<Vec<f64>>,
    // Columns with date-formatted numbers between two whole seconds.
    fractional: Vec<bool>,
    // Columns holding a formula without a saved result or an unknown cell.
    pub(super) unusable: Vec<bool>,
    date_1904: bool,
    formats: HashMap<u32, String>,
    pub(super) key: fn(&str) -> Box<str>,
}

/// The key under which a cache holds a member. Text that differs only in case
/// is one member, but a number and its digits are two.
#[inline(never)]
pub fn identity(item: &Item, key: fn(&str) -> Box<str>) -> Box<str> {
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

/// The date and time Excel saves in SpreadsheetML for a date-formatted number.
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

impl Source {
    /// Borrow the cache fields in source-column order.
    pub fn definition(&self) -> &Definition {
        &self.cache
    }

    /// Borrow the cache rows in source-row order.
    pub fn records(&self) -> &Records {
        &self.records
    }

    /// Excel calendar components of a numeric date member, to the nearest second.
    /// Unlike SpreadsheetML, the displayed calendar includes 1900-01-00
    /// and the fictitious leap day 1900-02-29.
    pub fn member_date(&self, field: usize, item: usize) -> Option<(u16, u16, u8, u8, u8, u8)> {
        let (serial, _) = self.serials.get(field)?.get(item)?.as_ref()?;
        let seconds = (serial * 86_400.0).round() as u64;
        let (year, month, day) = crate::number_format::calendar(seconds / 86_400, self.date_1904);
        Some((
            year as u16,
            month as u16,
            day as u8,
            (seconds / 3600 % 24) as u8,
            (seconds / 60 % 60) as u8,
            (seconds % 60) as u8,
        ))
    }

    /// Carry over the refresh policy of an existing cache.
    pub fn set_refresh(&mut self, on_load: bool, versions: [u8; 3]) {
        self.cache.refresh_on_load = on_load;
        [
            self.cache.created_version,
            self.cache.refreshed_version,
            self.cache.min_refreshable_version,
        ] = versions;
    }

    /// Automatic sorting puts calendar items after errors. Manual pivot
    /// items still compare numeric dates with other worksheet numbers.
    pub(super) fn sorted(&self, field: usize, sort: Order, scores: &[f64]) -> Vec<u32> {
        Self::order_members(
            &self.cache.cache_fields[field].shared_items,
            self.key,
            &self.serials[field],
            sort,
            scores,
        )
    }

    /// Order the members of an unused cache field as a new pivot would.
    #[doc(hidden)]
    pub fn member_order(items: &[Item], key: fn(&str) -> Box<str>) -> Vec<u32> {
        Self::order_members(items, key, &[], Order::Manual, &[])
    }

    fn order_members(
        items: &[Item],
        key: fn(&str) -> Box<str>,
        serials: &[Option<(f64, u32)>],
        sort: Order,
        scores: &[f64],
    ) -> Vec<u32> {
        // The bits of a float in the order of `f64::total_cmp`.
        let bits = |n: f64| {
            let bits = n.to_bits().cast_signed();
            bits ^ ((bits >> 63) & i64::MAX)
        };
        // A heap yields the order with far less code than another sort.
        let automatic = sort != Order::Manual;
        let mut order = BinaryHeap::new();
        for (item, index) in items.iter().zip(0u32..) {
            let (rank, number, text) = match item {
                Item::Number(n) => (0, bits(*n), None),
                Item::DateTime(d) if automatic => (5, 0, Some(d)),
                Item::DateTime(d) => match serials.get(index as usize) {
                    Some(Some((n, _))) => (0, bits(*n), None),
                    _ => (1, 0, Some(d)),
                },
                Item::String(s) => (2, 0, Some(s)),
                Item::Boolean(b) => (3, i64::from(*b), None),
                Item::Missing => (6, 0, None),
                // Excel compares the built-in errors by descending error code.
                Item::Error(e) if automatic => {
                    let code = crate::formula::ErrorValue::from_text(e)
                        .map_or(0, crate::formula::ErrorValue::code);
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
        let key = self.key;
        let exact = |name| self.headings.get(&key(name)).map(|&i| i as usize);
        exact(name)
            .or_else(|| exact(name.trim()))
            .or_else(|| {
                let name = key(name.trim());
                columns.iter().position(|c| key(c.name.trim()) == name)
            })
            .or_else(|| name.trim().parse().ok().filter(|&i| i < columns.len()))
    }

    fn display(n: f64, code: &str, date_1904: bool) -> String {
        crate::number_format::display(&litchi_core::sheet::CellValue::Float(n), code, date_1904)
            .to_string()
    }
    fn shown(&self, style: u32, n: f64) -> String {
        Self::display(n, &self.formats[&style], self.date_1904)
    }
    /// A numeric member as a subtotal caption shows it, if the field holds dates.
    pub(super) fn date_caption(&self, field: usize, index: usize) -> Option<String> {
        let column = &self.cache.cache_fields[field];
        if let Some(Some((serial, style))) = self.serials[field].get(index) {
            return Some(if column.num_fmt_id == Some(0) {
                Self::display(*serial, "m/d/yyyy", self.date_1904)
            } else {
                self.shown(*style, *serial)
            });
        }
        match (&column.shared_items[index], self.date_formats[field]) {
            (Item::Number(n), Some(style)) => Some(self.shown(style, *n)),
            _ => None,
        }
    }
    /// Keep sub-second values as numbers where they are measured.
    pub fn plain(&self, values: &[(String, Subtotal)]) -> Vec<usize> {
        values
            .iter()
            .filter_map(|(name, _)| self.locate(name))
            .filter(|&i| self.fractional[i])
            .collect()
    }
}

/// Row-major cache builder. All fields are interned, including empty cells.
pub struct Input {
    source: Source,
    record: CacheRecord,
    dictionaries: Vec<HashMap<Box<str>, u32>>,
    bytes: usize,
}
impl Input {
    /// Start a source with the worksheet name or the referenced table or name.
    pub fn new(
        sheet: usize,
        area: Rect,
        qualified: Option<String>,
        name: Option<String>,
        date_1904: bool,
        key: fn(&str) -> Box<str>,
    ) -> Result<Self> {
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
        let mut cache = Definition {
            id: Some("rId1".into()),
            source_worksheet: qualified,
            source_ref: name.is_none().then(|| area.a1()),
            source_name: name,
            record_count: Some(area.rows() - 1),
            background_query: false,

            ..Definition::default()
        };
        cache.cache_fields.resize_with(width, Field::default);
        let records = Records::default();
        let mut serials = Vec::new();
        serials.resize_with(width, Vec::new);
        let mut numbers = Vec::new();
        numbers.resize_with(width, Vec::new);
        let fractional = vec![false; width];
        let unusable = vec![false; width];

        let mut dictionaries = Vec::new();
        dictionaries.resize_with(width, HashMap::new);

        Ok(Self {
            source: Source {
                sheet,
                area,
                cache,
                records,
                serials,
                date_formats: vec![None; width],
                numbers,
                fractional,
                unusable,
                headings: HashMap::new(),
                date_1904,
                key,
                formats: HashMap::new(),
            },
            record: CacheRecord::default(),
            dictionaries,
            bytes: 0,
        })
    }
    /// A missing cached result makes its column unavailable as a pivot field.
    pub fn unavailable(&mut self) -> Result<()> {
        let i = if self.source.headings.len() < self.source.unusable.len() {
            self.source.headings.len()
        } else {
            self.record.values.len()
        };
        self.source.unusable[i] = true;
        self.push(Item::Missing, None)
    }
    /// Feed a numeric cell with its worksheet style, number format and display code.
    pub fn number(
        &mut self,
        n: f64,
        style: u32,
        id: u32,
        code: &str,
        date: bool,
        plain: &[usize],
    ) -> Result<()> {
        let s = &mut self.source;
        if s.headings.len() < s.cache.cache_fields.len() {
            return self.item(Item::String(Source::display(
                n,
                code,
                self.source.date_1904,
            )));
        }
        let i = self.record.values.len();
        let format = &mut s.cache.cache_fields[i].num_fmt_id;
        if date && format.is_none() {
            s.date_formats[i] = Some(style);
            s.formats.entry(style).or_insert_with(|| code.to_owned());
        }
        format.get_or_insert(id);
        if date && let Some(text) = date_text(n, s.date_1904) {
            s.formats.entry(style).or_insert_with(|| code.to_owned());
            let seconds = n * 86400.0;
            s.fractional[i] |= (seconds - seconds.round()).abs() > 1e-4;
            let item = if plain.contains(&i) {
                Item::Number(n)
            } else {
                Item::DateTime(text)
            };
            return self.push(item, Some((n, style)));
        }
        self.item(Item::Number(n))
    }
    /// Feed a source value, using Missing for absent cells.
    pub fn item(&mut self, item: Item) -> Result<()> {
        self.push(item, None)
    }
    fn push(&mut self, item: Item, mut serial: Option<(f64, u32)>) -> Result<()> {
        let Source {
            area,
            cache,
            records,
            headings,
            key,
            unusable,
            numbers,
            serials,
            ..
        } = &mut self.source;
        if records.records.len() >= area.rows() as usize - 1 {
            return Err(bad("source", "too many cells"));
        }
        let heading = headings.len() < cache.cache_fields.len();
        let i = if heading {
            headings.len()
        } else {
            self.record.values.len()
        };
        let field = &mut cache.cache_fields[i];
        if heading {
            let label = item.as_string();
            if unusable[i] {
                return Err(unsupported("source", "a pivot heading has no saved value"));
            }
            // Excel numbers repeated headings from the second one on.
            field.name.clone_from(&label);
            let mut suffix = 1;
            while *headings.entry(key(&field.name)).or_insert(i as u32) != i as u32 {
                if suffix > i + 1 {
                    return Err(bad("source", "pivot headings cannot be distinguished"));
                }
                suffix += 1;
                field.name = format!("{label}{suffix}");
            }
            if label.trim().is_empty() || field.name.encode_utf16().count() > 255 {
                return Err(bad(
                    "source",
                    "pivot headings must be nonempty and at most 255 characters",
                ));
            }
            return Ok(());
        }
        if matches!(item, Item::DateTime(_))
            && let Some((number, _)) = &serial
        {
            numbers[i].resize(records.records.len(), f64::NAN);
            numbers[i].push(*number);
        }
        let label = identity(&item, *key);
        let length = label.len();
        let id = *self.dictionaries[i].entry(label).or_insert_with(|| {
            let index = field.shared_items.len() as u32;
            self.bytes += length;
            if serial.is_some() {
                serials[i].resize_with(index as usize + 1, || None);
                serials[i][index as usize] = serial.take();
            }
            field.shared_items.push(item);
            index
        });
        if self.bytes > 32 * 1024 * 1024 {
            return Err(unsupported(
                "source",
                "pivot member text exceeds the cache budget",
            ));
        }
        if self.record.values.is_empty() {
            self.record.values.reserve_exact(area.columns() as usize);
        }
        self.record.values.push(Item::Index(id));
        if self.record.values.len() == area.columns() as usize {
            records.records.push(std::mem::take(&mut self.record));
        }

        Ok(())
    }
    /// Check that the input covers the entire source rectangle.
    pub fn finish(self) -> Result<Source> {
        if self.source.records.records.len() != self.source.area.rows() as usize - 1
            || !self.record.values.is_empty()
        {
            return Err(bad("source", "incomplete pivot source"));
        }
        Ok(self.source)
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
