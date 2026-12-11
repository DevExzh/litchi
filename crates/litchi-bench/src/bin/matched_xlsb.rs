//! Matched whole-workbook XLSB reads in independently measurable processes.

use std::error::Error;
use std::io::Cursor;
use std::sync::Arc;

use calamine::{Data, Reader, SheetType, Xlsb};
use litchi::common::OwnedSource;
use litchi::common::sheet::{Cell as _, CellValue};
use litchi::xlsb::{Builder, SourceBackedWorkbook, builder::Worksheet};

type Result<T> = std::result::Result<T, Box<dyn Error>>;

#[derive(Debug, PartialEq)]
enum Scalar {
    Number(f64),
    Bool(bool),
    Text(String),
    Error(String),
}

#[derive(Debug, PartialEq)]
struct Values {
    sheet: String,
    cells: Vec<(u32, u32, Scalar)>,
}

fn litchi_values(bytes: Vec<u8>) -> Result<Vec<Values>> {
    let book = SourceBackedWorkbook::from_read_at(Arc::new(OwnedSource::new(bytes)))?;
    let mut result = Vec::new();
    for sheet in book.worksheets()? {
        let grid = sheet.grid()?;
        let mut cells = Vec::new();
        for cell in grid.cells_in("A1:XFD1048576")? {
            let value = cell.cached_value().unwrap_or_else(|| cell.value());
            let value = match value {
                CellValue::Empty
                | CellValue::Formula {
                    cached_value: None, ..
                } => continue,
                CellValue::Float(number) | CellValue::DateTime(number) => Scalar::Number(*number),
                CellValue::Int(number) => Scalar::Number(*number as f64),
                CellValue::Bool(bit) => Scalar::Bool(*bit),
                CellValue::String(text) => Scalar::Text(text.clone()),
                CellValue::Error(error) => Scalar::Error(error.clone()),
                CellValue::Formula { .. } => {
                    return Err("unexpected nested XLSB formula cache".into());
                },
            };
            cells.push((cell.row(), cell.column(), value));
        }
        result.push(Values {
            sheet: sheet.name()?.to_owned(),
            cells,
        });
    }
    Ok(result)
}

fn calamine_values(bytes: Vec<u8>) -> Result<Vec<Values>> {
    let mut book = Xlsb::new(Cursor::new(bytes))?;
    let mut result = Vec::new();
    for sheet in book.sheets_metadata().to_vec() {
        if sheet.typ != SheetType::WorkSheet {
            continue;
        }
        let range = book.worksheet_range(&sheet.name)?;
        let origin = range.start().unwrap_or_default();
        let mut cells = Vec::new();
        for (row, column, value) in range.used_cells() {
            let value = match value {
                Data::Empty => continue,
                Data::Float(number) => Scalar::Number(*number),
                Data::Int(number) => Scalar::Number(*number as f64),
                Data::DateTime(date) => Scalar::Number(date.as_f64()),
                Data::Bool(bit) => Scalar::Bool(*bit),
                Data::String(text) => Scalar::Text(text.clone()),
                Data::Error(error) => Scalar::Error(error.to_string()),
                Data::DateTimeIso(_) | Data::DurationIso(_) => {
                    return Err("unexpected ISO date in XLSB".into());
                },
            };
            cells.push((
                origin.0 + u32::try_from(row)?,
                origin.1 + u32::try_from(column)?,
                value,
            ));
        }
        result.push(Values {
            sheet: sheet.name,
            cells,
        });
    }
    Ok(result)
}

fn generate(count: u32, path: &str) -> Result<()> {
    let mut book = Builder::new();
    for start in (0..count).step_by(100_000) {
        let mut sheet = Worksheet::new(format!("Data{}", start / 100_000 + 1));
        for index in 0..(count - start).min(100_000) {
            let row = index / 20;
            let col = index % 20;
            match col {
                0 | 10 => sheet.set_cell(row, col, "recurring text"),
                1 | 11 => sheet.set_cell(row, col, row % 2 == 0),
                _ => sheet.set_cell(row, col, f64::from(start + index) + 0.25),
            }
        }
        book.add_worksheet(sheet);
    }
    book.build()?.write_to(std::fs::File::create(path)?)?;
    Ok(())
}

fn main() -> Result<()> {
    let args: Vec<_> = std::env::args().skip(1).collect();
    if let [op, count, path] = args.as_slice()
        && op == "generate"
    {
        return generate(count.parse()?, path);
    }
    let [op, path] = args.as_slice() else {
        return Err("usage: matched_xlsb generate COUNT FILE | check|litchi|calamine FILE".into());
    };
    let bytes = std::fs::read(path)?;
    let sheets = match op.as_str() {
        "litchi" => litchi_values(bytes)?,
        "calamine" => calamine_values(bytes)?,
        "check" => {
            let actual = litchi_values(bytes.clone())?;
            let expected = calamine_values(bytes)?;
            if actual != expected {
                for (left, right) in actual.iter().zip(&expected) {
                    if left != right {
                        let first = left
                            .cells
                            .iter()
                            .zip(&right.cells)
                            .position(|(a, b)| a != b)
                            .unwrap_or(left.cells.len().min(right.cells.len()));
                        return Err(format!(
                            "worksheets {:?} / {:?}, entry {first}: {:?} / {:?}",
                            left.sheet,
                            right.sheet,
                            left.cells.get(first),
                            right.cells.get(first)
                        )
                        .into());
                    }
                }
                return Err(format!(
                    "worksheet counts differ: {} / {}",
                    actual.len(),
                    expected.len()
                )
                .into());
            }
            actual
        },
        _ => return Err(format!("unknown operation {op}").into()),
    };
    println!(
        "{} worksheets, {} nonblank cells",
        sheets.len(),
        sheets.iter().map(|sheet| sheet.cells.len()).sum::<usize>()
    );
    Ok(())
}
