//! ODS worksheets of the generic sheet traits.
//!
//! A worksheet borrows the handle's parsed worksheet and its content index
//! (built once per snapshot and sheet, the index queries and views use):
//! padding runs of empty, styled cells are not cells of the worksheet, and
//! its extent ends at the last row and column holding content. Each read
//! converts the cell it reaches.
//!
//! Values convert as follows: strings keep their text; numbers,
//! percentages (in the stored fractional domain) and currency amounts
//! become [`CellValue::Float`]; booleans become [`CellValue::Bool`]; a date
//! becomes a [`CellValue::DateTime`] serial: days since the workbook's
//! null date (`table:null-date`, 1899-12-30 by default), its time of day the
//! fraction; and a time (an ISO 8601 duration) becomes a
//! [`CellValue::DateTime`] count of days; a value type the leaf does not
//! interpret, or a date or time it cannot parse, keeps its displayed text as
//! a [`CellValue::String`]. A cell with a formula becomes a
//! [`CellValue::Formula`] whose expression is the stored OpenFormula text
//! without its namespace prefix and `=`, and whose cached value is the
//! converted stored value.
//!
//! Date serials count days of the proleptic Gregorian calendar. With the
//! default null date they equal the 1900 date system's serials from
//! 1900-03-01 on; that system counts a 1900-02-29 that never existed, so
//! its serials of earlier dates are one more than these. A time-zone
//! designator on a date is ignored: the serial is the wall-clock date and
//! time as written, as spreadsheet serials carry no zone.

use std::borrow::Cow;

use litchi_core::FileFormat;
use litchi_core::sheet::CellValue;
use litchi_ods::{Cell, CellValue as OdsValue, Sheet};

use super::owned::{OwnedCell, parse_coordinate, zero_based};
use crate::format::ods::Ods;
use crate::format::ods::index::{Entry, SheetIndex};
use crate::{Code, Error, Result};

const SECONDS_PER_DAY: f64 = 86_400.0;

/// One ODS worksheet, borrowed from its handle.
pub(crate) struct OdsSheet<'a> {
    sheet: &'a Sheet,
    index: &'a SheetIndex,
    /// The day number date serials count from.
    epoch: i64,
}

impl<'a> OdsSheet<'a> {
    /// The worksheet at zero-based `position` of `handle`.
    pub(crate) fn at(handle: &'a Ods, position: usize) -> Result<Self> {
        let sheets = handle.worksheets()?;
        let sheet = sheets.get(position).ok_or_else(|| {
            Error::new(
                Code::NotFound,
                "the ODS worksheet index is past the last worksheet",
            )
            .with_format(FileFormat::Ods)
        })?;
        let index = handle.cache().sheet(sheets, position)?;
        let epoch = null_date(handle.null_date().as_deref());
        Ok(Self {
            sheet,
            index,
            epoch,
        })
    }

    /// The first worksheet of `handle` named exactly `name`.
    pub(crate) fn named(handle: &'a Ods, name: &str) -> Result<Self> {
        let position = handle
            .worksheets()?
            .iter()
            .position(|sheet| sheet.name == name)
            .ok_or_else(|| {
                Error::new(Code::NotFound, "no ODS worksheet has that name")
                    .with_format(FileFormat::Ods)
            })?;
        Self::at(handle, position)
    }

    /// The last content row and column, zero-based.
    fn last(&self) -> Option<(u32, u32)> {
        let (row, _) = self.index.row_entries().last()?;
        Some((*row, self.index.last_column()?))
    }

    fn value_at(&self, row: u32, column: u32) -> CellValue {
        self.sheet
            .cell(row as usize, column as usize)
            .map_or(CellValue::Empty, |cell| convert(cell, self.epoch))
    }

    pub(crate) fn cell(&self, row: u32, column: u32) -> Result<OwnedCell> {
        let (zero_row, zero_column) = zero_based(row, column, FileFormat::Ods)?;
        Ok(OwnedCell::new(
            row,
            column,
            self.value_at(zero_row, zero_column),
        ))
    }

    pub(crate) fn cell_by_coordinate(&self, coordinate: &str) -> Result<OwnedCell> {
        let (row, column) = parse_coordinate(coordinate, FileFormat::Ods)?;
        self.cell(row, column)
    }

    pub(crate) fn cell_value(&self, row: u32, column: u32) -> Result<Cow<'a, CellValue>> {
        let (row, column) = zero_based(row, column, FileFormat::Ods)?;
        Ok(Cow::Owned(self.value_at(row, column)))
    }

    /// The content cells, row-major.
    pub(crate) fn cells(&self) -> Cells<'a> {
        Cells {
            sheet: self.sheet,
            entries: self.index.cells().iter(),
            epoch: self.epoch,
        }
    }

    pub(crate) fn column_count(&self) -> usize {
        self.last().map_or(0, |(_, column)| column as usize + 1)
    }

    pub(crate) fn dimensions(&self) -> Option<(u32, u32, u32, u32)> {
        let (first_row, _) = self.index.row_entries().first()?;
        let first_column = *self.index.columns().first()?;
        let (last_row, last_column) = self.last()?;
        Some((
            first_row + 1,
            first_column + 1,
            last_row + 1,
            last_column + 1,
        ))
    }

    pub(crate) fn name(&self) -> &str {
        &self.sheet.name
    }

    pub(crate) fn row(&self, row_idx: usize) -> Result<Cow<'a, [CellValue]>> {
        let row = u32::try_from(row_idx)
            .ok()
            .filter(|row| (*row as usize) < self.row_count())
            .ok_or_else(|| {
                Error::new(Code::OutOfRange, "the row is past the worksheet's last row")
                    .with_format(FileFormat::Ods)
            })?;
        Ok(Cow::Owned(self.dense_row(row)))
    }

    /// Row `row` as one value per column through the last content column.
    fn dense_row(&self, row: u32) -> Vec<CellValue> {
        let mut values = vec![CellValue::Empty; self.column_count()];
        for entry in self.index.row_cells(row) {
            if let (Some(slot), Some(cell)) = (
                values.get_mut(entry.column as usize),
                entry.cell(self.sheet),
            ) {
                *slot = convert(cell, self.epoch);
            }
        }
        values
    }

    pub(crate) fn row_count(&self) -> usize {
        self.last().map_or(0, |(row, _)| row as usize + 1)
    }

    /// The rows through the last content row, each built when the iterator
    /// reaches it.
    pub(crate) fn rows(&self) -> Rows<'a> {
        Rows {
            sheet: OdsSheet {
                sheet: self.sheet,
                index: self.index,
                epoch: self.epoch,
            },
            next: 0,
        }
    }
}

/// The content cells of an [`OdsSheet`].
pub(crate) struct Cells<'a> {
    sheet: &'a Sheet,
    entries: std::slice::Iter<'a, Entry>,
    epoch: i64,
}

impl Iterator for Cells<'_> {
    type Item = Result<OwnedCell>;

    fn next(&mut self) -> Option<Self::Item> {
        let entry = self.entries.next()?;
        let value = entry
            .cell(self.sheet)
            .map_or(CellValue::Empty, |cell| convert(cell, self.epoch));
        Some(Ok(OwnedCell::new(entry.row + 1, entry.column + 1, value)))
    }
}

/// The rows of an [`OdsSheet`].
pub(crate) struct Rows<'a> {
    sheet: OdsSheet<'a>,
    next: u32,
}

impl<'a> Iterator for Rows<'a> {
    type Item = Result<Cow<'a, [CellValue]>>;

    fn next(&mut self) -> Option<Self::Item> {
        if self.next as usize >= self.sheet.row_count() {
            return None;
        }
        let row = self.sheet.dense_row(self.next);
        self.next += 1;
        Some(Ok(Cow::Owned(row)))
    }
}

/// The worksheets of an ODS handle, in document order.
pub(crate) struct Worksheets<'a> {
    handle: &'a Ods,
    next: usize,
}

impl<'a> Worksheets<'a> {
    pub(crate) const fn new(handle: &'a Ods) -> Self {
        Self { handle, next: 0 }
    }
}

impl<'a> Iterator for Worksheets<'a> {
    type Item = Result<OdsSheet<'a>>;

    fn next(&mut self) -> Option<Self::Item> {
        let count = match self.handle.worksheets() {
            Ok(sheets) => sheets.len(),
            Err(error) => {
                // Report a failed catalog read once.
                return (self.next != usize::MAX).then(|| {
                    self.next = usize::MAX;
                    Err(error)
                });
            },
        };
        if self.next >= count {
            return None;
        }
        let sheet = OdsSheet::at(self.handle, self.next);
        self.next += 1;
        Some(sheet)
    }
}

/// The [`CellValue`] of an ODS cell run, its dates counted from the day
/// number `epoch`.
pub(crate) fn convert(cell: &Cell, epoch: i64) -> CellValue {
    let value = match &cell.value {
        OdsValue::Empty if cell.text.is_empty() => CellValue::Empty,
        OdsValue::Empty | OdsValue::Unknown { .. } => CellValue::String(cell.text.clone()),
        OdsValue::Text(text) => CellValue::String(text.clone()),
        OdsValue::Number(value)
        | OdsValue::Percentage(value)
        | OdsValue::Currency { value, .. } => CellValue::Float(*value),
        OdsValue::Boolean(value) => CellValue::Bool(*value),
        OdsValue::Date(lexical) => date_serial(lexical, epoch)
            .map_or_else(|| CellValue::String(cell.text.clone()), CellValue::DateTime),
        OdsValue::Time(lexical) => duration_days(lexical)
            .map_or_else(|| CellValue::String(cell.text.clone()), CellValue::DateTime),
    };
    match &cell.formula {
        Some(formula) => CellValue::Formula {
            formula: formula_expression(formula).to_owned(),
            cached_value: (!matches!(value, CellValue::Empty)).then(|| Box::new(value)),
            is_array: false,
            array_range: None,
        },
        None => value,
    }
}

/// The expression of a stored formula: without a namespace prefix such as
/// `of:` and without the leading `=`.
fn formula_expression(formula: &str) -> &str {
    let unprefixed = match formula.split_once(':') {
        Some((prefix, rest))
            if rest.starts_with('=')
                && !prefix.is_empty()
                && prefix.bytes().all(|byte| byte.is_ascii_alphanumeric()) =>
        {
            rest
        },
        _ => formula,
    };
    unprefixed.strip_prefix('=').unwrap_or(unprefixed)
}

/// Days from 1970-01-01 to the proleptic Gregorian date.
fn days_from_civil(year: i64, month: i64, day: i64) -> i64 {
    let year = if month <= 2 { year - 1 } else { year };
    let era = year.div_euclid(400);
    let year_of_era = year - era * 400;
    let month_index = (month + 9) % 12;
    let day_of_year = (153 * month_index + 2) / 5 + day - 1;
    let day_of_era = year_of_era * 365 + year_of_era / 4 - year_of_era / 100 + day_of_year;
    era * 146_097 + day_of_era - 719_468
}

/// The day number of 1899-12-30, the ODF default null date.
const DEFAULT_NULL_DATE: i64 = -25_569;

/// The day number of a workbook's null date: its `table:null-date`, or
/// 1899-12-30 when it declares none or one that does not parse.
pub(crate) fn null_date(declared: Option<&str>) -> i64 {
    declared
        .and_then(|lexical| civil_days(strip_zone(lexical).split('T').next()?))
        .unwrap_or(DEFAULT_NULL_DATE)
}

/// `lexical` without a trailing time-zone designator (`Z`, `+hh:mm`,
/// `-hh:mm`): the wall-clock date and time as written.
fn strip_zone(lexical: &str) -> &str {
    if let Some(rest) = lexical.strip_suffix('Z') {
        return rest;
    }
    let bytes = lexical.as_bytes();
    if bytes.len() > 6 {
        let sign = bytes[bytes.len() - 6];
        let zone = &lexical[lexical.len() - 5..];
        if (sign == b'+' || sign == b'-')
            && zone.as_bytes()[2] == b':'
            && zone.bytes().filter(u8::is_ascii_digit).count() == 4
        {
            return &lexical[..lexical.len() - 6];
        }
    }
    lexical
}

/// The day number of a `YYYY-MM-DD` date.
fn civil_days(date: &str) -> Option<i64> {
    let mut parts = date.splitn(3, '-');
    let year: i64 = parts.next()?.parse().ok()?;
    let month: i64 = parts.next()?.parse().ok()?;
    let day: i64 = parts.next()?.parse().ok()?;
    if !(1..=12).contains(&month) || !(1..=31).contains(&day) {
        return None;
    }
    Some(days_from_civil(year, month, day))
}

/// The serial of an `xsd:date` or `xsd:dateTime` lexical value counted
/// from the day number `epoch`; `None` when it does not parse. A
/// time-zone designator is ignored: the value is the wall-clock date and
/// time as written.
fn date_serial(lexical: &str, epoch: i64) -> Option<f64> {
    let lexical = strip_zone(lexical);
    let (date, time) = match lexical.split_once('T') {
        Some((date, time)) => (date, Some(time)),
        None => (lexical, None),
    };
    let days = civil_days(date)? - epoch;
    let seconds = match time {
        Some(time) => {
            let mut fields = time.splitn(3, ':');
            let hours: f64 = fields.next()?.parse().ok()?;
            let minutes: f64 = fields.next()?.parse().ok()?;
            let seconds: f64 = fields
                .next()
                .map_or(Some(0.0), |field| field.parse().ok())?;
            hours * 3_600.0 + minutes * 60.0 + seconds
        },
        None => 0.0,
    };
    Some(days as f64 + seconds / SECONDS_PER_DAY)
}

/// The length in days of an ISO 8601 duration such as `PT12H30M00S` or
/// `P1DT2H`; `None` when it does not parse.
fn duration_days(lexical: &str) -> Option<f64> {
    let (negative, rest) = match lexical.strip_prefix('-') {
        Some(rest) => (true, rest),
        None => (false, lexical),
    };
    let rest = rest.strip_prefix('P')?;
    let (date, time) = rest.split_once('T').unwrap_or((rest, ""));
    let seconds = designators(date, &[('D', 86_400.0)])?
        + designators(time, &[('H', 3_600.0), ('M', 60.0), ('S', 1.0)])?;
    let days = seconds / SECONDS_PER_DAY;
    Some(if negative { -days } else { days })
}

/// The seconds a run of `<number><designator>` fields adds up to, each
/// designator scaled as `units` lists it; `None` when a field does not
/// parse.
fn designators(fields: &str, units: &[(char, f64)]) -> Option<f64> {
    let mut seconds = 0.0;
    let mut start = 0;
    for (offset, character) in fields.char_indices() {
        if character.is_ascii_digit() || character == '.' {
            continue;
        }
        let scale = units
            .iter()
            .find(|(unit, _)| *unit == character)
            .map(|(_, scale)| *scale)?;
        seconds += fields[start..offset].parse::<f64>().ok()? * scale;
        start = offset + character.len_utf8();
    }
    (start == fields.len()).then_some(seconds)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn dates_are_serials_from_the_odf_null_date() {
        let epoch = null_date(None);
        assert_eq!(date_serial("1899-12-31", epoch), Some(1.0));
        assert_eq!(date_serial("1900-03-01", epoch), Some(61.0));
        assert_eq!(date_serial("2024-01-15", epoch), Some(45_306.0));
        assert_eq!(date_serial("2024-01-15T12:00:00", epoch), Some(45_306.5));
        assert_eq!(date_serial("not a date", epoch), None);
        // A zone is ignored: the wall-clock value as written.
        assert_eq!(date_serial("2024-01-15T12:00:00Z", epoch), Some(45_306.5));
        assert_eq!(
            date_serial("2024-01-15T12:00:00+05:30", epoch),
            Some(45_306.5)
        );
        assert_eq!(date_serial("2024-01-15-08:00", epoch), Some(45_306.0));
        // A declared null date moves the epoch (StarCalc's 1904-01-01).
        let starcalc = null_date(Some("1904-01-01"));
        assert_eq!(date_serial("1904-01-02", starcalc), Some(1.0));
        assert_eq!(null_date(Some("garbage")), epoch);
    }

    #[test]
    fn durations_are_fractions_of_days() {
        assert_eq!(duration_days("PT12H00M00S"), Some(0.5));
        assert_eq!(duration_days("P1DT6H"), Some(1.25));
        assert_eq!(duration_days("-PT6H"), Some(-0.25));
        assert_eq!(duration_days("12:00"), None);
    }

    #[test]
    fn formulas_lose_their_namespace_and_equals_sign() {
        assert_eq!(formula_expression("of:=SUM([.A1:.A3])"), "SUM([.A1:.A3])");
        assert_eq!(formula_expression("=A1+1"), "A1+1");
        assert_eq!(formula_expression("[.A1]"), "[.A1]");
        assert_eq!(formula_expression("A1:A2"), "A1:A2");
    }
}
