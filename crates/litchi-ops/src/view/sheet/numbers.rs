//! Numbers tables as worksheets of the generic sheet traits.
//!
//! A Numbers sheet is a canvas holding any number of tables, each with its
//! own grid; a worksheet of the generic traits is one grid. The mapping is:
//!
//! - a sheet holding exactly one table is one worksheet, named after the
//!   sheet;
//! - a sheet holding several tables is one worksheet per table, in the
//!   sheet's table order, named `"{sheet}: {table}"`;
//! - a sheet holding no table is one empty worksheet, named after the sheet.
//!
//! Worksheet names are unique, so a name looks up exactly one worksheet:
//! when a name is already taken by an earlier worksheet (a sheet named
//! `"Sheet 2: Data"` beside a sheet `"Sheet 2"` holding several tables, one
//! of them `"Data"`), the later worksheet takes the name followed by
//! `" (2)"`, `" (3)"` and so on: the first suffix no worksheet name, built
//! or suffixed, already uses.
//!
//! Worksheets keep workbook order: the worksheets of the first sheet, then
//! those of the second. A worksheet's grid is its table's declared extent,
//! header rows and columns included, with `A1` at the table's top-left
//! cell.
//!
//! An exact decimal that would lose digits as a float becomes an integer
//! if it fits in an i64, otherwise its decimal spelling is returned as text.
//! Other numbers, text, booleans and error text keep their kind.
//! A date (seconds since 2001-01-01) becomes a
//! [`CellValue::DateTime`] serial in the 1900 date system; a duration becomes
//! a [`CellValue::Float`] count of days; a formula becomes a
//! [`CellValue::Formula`] with its typed cached result when the package stores
//! one, whose expression is the leaf's rendered formula.

use std::borrow::Cow;

use litchi_core::FileFormat;
use litchi_core::sheet::CellValue;
use litchi_numbers::cell::Value;
use litchi_numbers::table::{At, FormulaCachedValue};

use super::owned::{OwnedCell, parse_coordinate, zero_based};
use crate::{Code, Error, Result};

/// The 1900-system serial of 2001-01-01, the Apple reference date.
const APPLE_EPOCH_SERIAL: f64 = 36_892.0;
const SECONDS_PER_DAY: f64 = 86_400.0;

/// What one worksheet reads: a sheet, and one of its tables unless the
/// sheet has none.
#[derive(Debug, Clone, Copy)]
struct Target {
    sheet: usize,
    table: Option<usize>,
}

/// The worksheets of a Numbers workbook: their names and what each reads.
#[derive(Debug)]
pub(crate) struct Catalog {
    names: Box<[String]>,
    targets: Box<[Target]>,
}

impl Catalog {
    /// The worksheets of `package`, mapped as the module describes.
    pub(crate) fn build(package: &litchi_numbers::Package) -> Self {
        let mut names = Vec::new();
        let mut targets = Vec::new();
        for (sheet_index, sheet) in package.sheets().iter().enumerate() {
            match sheet.table_count() {
                0 => {
                    names.push(sheet.name().to_owned());
                    targets.push(Target {
                        sheet: sheet_index,
                        table: None,
                    });
                },
                1 => {
                    names.push(sheet.name().to_owned());
                    targets.push(Target {
                        sheet: sheet_index,
                        table: Some(0),
                    });
                },
                _ => {
                    for (table_index, table) in sheet.tables().enumerate() {
                        names.push(format!("{}: {}", sheet.name(), table.name()));
                        targets.push(Target {
                            sheet: sheet_index,
                            table: Some(table_index),
                        });
                    }
                },
            }
        }
        Self {
            names: unique(names).into_boxed_slice(),
            targets: targets.into_boxed_slice(),
        }
    }

    /// The worksheet names, in workbook order.
    pub(crate) fn names(&self) -> &[String] {
        &self.names
    }

    /// The worksheet at zero-based `index`.
    pub(crate) fn sheet<'a>(
        &'a self,
        package: &'a litchi_numbers::Package,
        index: usize,
    ) -> Result<NumbersSheet<'a>> {
        let (Some(name), Some(target)) = (self.names.get(index), self.targets.get(index)) else {
            return Err(not_found(
                "the Numbers worksheet index is past the last worksheet",
            ));
        };
        let sheet = package
            .sheets()
            .get(target.sheet)
            .ok_or_else(|| not_found("the Numbers sheet of a worksheet is missing"))?;
        let table = match target.table {
            Some(table) => Some(
                sheet
                    .tables()
                    .nth(table)
                    .ok_or_else(|| not_found("the Numbers table of a worksheet is missing"))?,
            ),
            None => None,
        };
        Ok(NumbersSheet { name, table })
    }

    /// The first worksheet named exactly `name`.
    pub(crate) fn sheet_by_name<'a>(
        &'a self,
        package: &'a litchi_numbers::Package,
        name: &str,
    ) -> Result<NumbersSheet<'a>> {
        let index = self
            .names
            .iter()
            .position(|candidate| candidate == name)
            .ok_or_else(|| not_found("no Numbers worksheet has that name"))?;
        self.sheet(package, index)
    }
}

/// `names`, each name an earlier one already took given the first free
/// `" (N)"` suffix, `N` counting from 2.
fn unique(names: Vec<String>) -> Vec<String> {
    let mut taken: std::collections::HashSet<String> = names.iter().cloned().collect();
    let mut assigned = std::collections::HashSet::new();
    names
        .into_iter()
        .map(|name| {
            if assigned.insert(name.clone()) {
                return name;
            }
            let mut suffix = 2_u32;
            loop {
                let candidate = format!("{name} ({suffix})");
                if !taken.contains(&candidate) {
                    taken.insert(candidate.clone());
                    assigned.insert(candidate.clone());
                    return candidate;
                }
                suffix += 1;
            }
        })
        .collect()
}

fn not_found(message: &'static str) -> Error {
    Error::new(Code::NotFound, message).with_format(FileFormat::Numbers)
}

/// The [`CellValue`] of a Numbers value.
pub(crate) fn convert(value: &Value, cache: Option<&FormulaCachedValue>) -> CellValue {
    match value {
        Value::Empty => CellValue::Empty,
        Value::Text(text) => CellValue::String(text.clone()),
        Value::Number(number) => CellValue::Float(number.get()),
        Value::Decimal(number) => {
            let spelling = number.to_string();
            spelling
                .parse::<i64>()
                .map(CellValue::Int)
                .unwrap_or_else(|_| CellValue::String(spelling))
        },
        Value::Boolean(value) => CellValue::Bool(*value),
        Value::Date(seconds) => {
            CellValue::DateTime(APPLE_EPOCH_SERIAL + seconds.get() / SECONDS_PER_DAY)
        },
        Value::Duration(seconds) => CellValue::Float(seconds.get() / SECONDS_PER_DAY),
        Value::Formula(formula) => CellValue::Formula {
            formula: formula.strip_prefix('=').unwrap_or(formula).to_owned(),
            cached_value: cache.map(|cache| Box::new(convert_cache(cache))),
            is_array: false,
            array_range: None,
        },
        Value::Error(error) => CellValue::Error(error.clone()),
    }
}

fn convert_cache(cache: &FormulaCachedValue) -> CellValue {
    match cache {
        FormulaCachedValue::Number(value) => CellValue::Float(value.get()),
        FormulaCachedValue::Text(value) => CellValue::String(value.clone()),
        FormulaCachedValue::Boolean(value) => CellValue::Bool(*value),
        FormulaCachedValue::Date(value) => {
            CellValue::DateTime(APPLE_EPOCH_SERIAL + value.get() / SECONDS_PER_DAY)
        },
        FormulaCachedValue::Duration(value) => CellValue::Float(value.get() / SECONDS_PER_DAY),
    }
}

/// One worksheet of a Numbers workbook, borrowed from its handle.
pub(crate) struct NumbersSheet<'a> {
    name: &'a str,
    table: Option<&'a litchi_numbers::Table>,
}

impl<'a> NumbersSheet<'a> {
    fn extent(&self) -> (u32, u32) {
        self.table
            .map_or((0, 0), |table| (table.row_count(), table.column_count()))
    }

    fn value_at(&self, row: u32, column: u32) -> CellValue {
        self.table
            .and_then(|table| {
                let position = At::new(row, column);
                table
                    .get(position)
                    .map(|value| convert(value, table.formula_cache(position)))
            })
            .unwrap_or(CellValue::Empty)
    }

    pub(crate) fn cell(&self, row: u32, column: u32) -> Result<OwnedCell> {
        let (zero_row, zero_column) = zero_based(row, column, FileFormat::Numbers)?;
        Ok(OwnedCell::new(
            row,
            column,
            self.value_at(zero_row, zero_column),
        ))
    }

    pub(crate) fn cell_by_coordinate(&self, coordinate: &str) -> Result<OwnedCell> {
        let (row, column) = parse_coordinate(coordinate, FileFormat::Numbers)?;
        self.cell(row, column)
    }

    pub(crate) fn cell_value(&self, row: u32, column: u32) -> Result<Cow<'a, CellValue>> {
        let (row, column) = zero_based(row, column, FileFormat::Numbers)?;
        Ok(Cow::Owned(self.value_at(row, column)))
    }

    /// The stored cells, row-major, straight from the leaf table.
    pub(crate) fn cells(&self) -> Cells<'a> {
        Cells {
            table: self.table,
            cells: self.table.map(
                |table| -> Box<dyn Iterator<Item = &'a litchi_numbers::Cell> + 'a> {
                    Box::new(table.iter_cells())
                },
            ),
        }
    }

    pub(crate) fn column_count(&self) -> usize {
        self.extent().1 as usize
    }

    pub(crate) fn dimensions(&self) -> Option<(u32, u32, u32, u32)> {
        let (rows, columns) = self.extent();
        (rows > 0 && columns > 0).then_some((1, 1, rows, columns))
    }

    pub(crate) fn name(&self) -> &str {
        self.name
    }

    pub(crate) fn row(&self, row_idx: usize) -> Result<Cow<'a, [CellValue]>> {
        let (rows, columns) = self.extent();
        let row = u32::try_from(row_idx)
            .ok()
            .filter(|row| *row < rows)
            .ok_or_else(|| {
                Error::new(Code::OutOfRange, "the row is past the table's last row")
                    .with_format(FileFormat::Numbers)
            })?;
        Ok(Cow::Owned(
            (0..columns)
                .map(|column| self.value_at(row, column))
                .collect(),
        ))
    }

    pub(crate) fn row_count(&self) -> usize {
        self.extent().0 as usize
    }

    /// The rows of the table's extent, each built when the iterator
    /// reaches it.
    pub(crate) fn rows(&self) -> Rows<'a> {
        Rows {
            sheet: NumbersSheet {
                name: self.name,
                table: self.table,
            },
            next: 0,
        }
    }
}

/// The stored cells of a [`NumbersSheet`].
pub(crate) struct Cells<'a> {
    table: Option<&'a litchi_numbers::Table>,
    cells: Option<Box<dyn Iterator<Item = &'a litchi_numbers::Cell> + 'a>>,
}

impl Iterator for Cells<'_> {
    type Item = Result<OwnedCell>;

    fn next(&mut self) -> Option<Self::Item> {
        let cell = self.cells.as_mut()?.next()?;
        let position = cell.position();
        Some(Ok(OwnedCell::new(
            position.row() + 1,
            position.column() + 1,
            convert(
                cell.value(),
                self.table.and_then(|table| table.formula_cache(position)),
            ),
        )))
    }
}

/// The rows of a [`NumbersSheet`].
pub(crate) struct Rows<'a> {
    sheet: NumbersSheet<'a>,
    next: usize,
}

impl<'a> Iterator for Rows<'a> {
    type Item = Result<Cow<'a, [CellValue]>>;

    fn next(&mut self) -> Option<Self::Item> {
        if self.next >= self.sheet.row_count() {
            return None;
        }
        let row = self.sheet.row(self.next);
        self.next += 1;
        Some(row)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn colliding_names_take_the_first_free_suffix() {
        let names = ["a", "b", "a", "a (2)", "a"].map(str::to_owned).to_vec();
        assert_eq!(unique(names), ["a", "b", "a (3)", "a (2)", "a (4)"]);
    }

    #[test]
    fn dates_and_durations_convert_to_day_serials() {
        let date = Value::Date(litchi_numbers::cell::FiniteF64::new(86_400.0).unwrap());
        assert_eq!(convert(&date, None), CellValue::DateTime(36_893.0));
        let duration = Value::Duration(litchi_numbers::cell::FiniteF64::new(43_200.0).unwrap());
        assert_eq!(convert(&duration, None), CellValue::Float(0.5));
        let formula = convert(&Value::Formula("=A1+1".to_owned()), None);
        assert!(
            matches!(formula, CellValue::Formula { ref formula, cached_value: None, .. } if formula == "A1+1")
        );
    }

    #[test]
    fn formula_cache_kinds_keep_their_cell_value_semantics() {
        let date = FormulaCachedValue::date(86_400.0).unwrap();
        assert_eq!(convert_cache(&date), CellValue::DateTime(36_893.0));
        let duration = FormulaCachedValue::duration(43_200.0).unwrap();
        assert_eq!(convert_cache(&duration), CellValue::Float(0.5));
        let text = FormulaCachedValue::Text("cached".to_owned());
        assert_eq!(convert_cache(&text), CellValue::String("cached".to_owned()));
        assert_eq!(
            convert_cache(&FormulaCachedValue::Boolean(true)),
            CellValue::Bool(true)
        );
    }
}
