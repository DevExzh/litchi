//! Matched all-worksheet cell reads through Litchi and Calamine.

use std::hint::black_box;
use std::io::Cursor;

use calamine::{Data, Reader, Xlsx, open_workbook_from_rs};
use criterion::{Criterion, criterion_group};
use litchi::sheet::{Cell as _, CellValue, Worksheet as _};

const AUTOFILTER: &[u8] = include_bytes!("../../../test-data/ooxml/xlsx/autofilter.xlsx");
const FORMATS: &[u8] = include_bytes!("../../../test-data/ooxml/xlsx/formats.xlsx");

#[derive(Debug, PartialEq)]
enum Value {
    Integer(i64),
    Float(f64),
    Bool(bool),
    Text(String),
    Error(String),
}

impl Value {
    // Excel dates stored as numbers have a format, not a distinct wire value.
    fn number(n: f64) -> Self {
        if n.fract() == 0.0 && n >= i64::MIN as f64 && n < -(i64::MIN as f64) {
            Self::Integer(n as i64)
        } else {
            Self::Float(n)
        }
    }
    fn from_litchi(value: &CellValue) -> Option<Self> {
        Some(match value {
            CellValue::Empty => return None,
            CellValue::Bool(b) => Self::Bool(*b),
            CellValue::Int(n) => Self::Integer(*n),
            CellValue::Float(n) | CellValue::DateTime(n) => Self::number(*n),
            CellValue::String(s) => Self::Text(s.clone()),
            CellValue::Error(s) => Self::Error(s.clone()),
            CellValue::Formula { cached_value, .. } => {
                return cached_value.as_deref().and_then(Self::from_litchi);
            },
        })
    }
    fn from_calamine(value: &Data) -> Option<Self> {
        Some(match value {
            Data::Empty => return None,
            Data::Int(n) => Self::Integer(*n),
            Data::Float(n) => Self::number(*n),
            Data::Bool(b) => Self::Bool(*b),
            Data::DateTime(d) => Self::number(d.as_f64()),
            Data::String(s) | Data::DateTimeIso(s) | Data::DurationIso(s) => Self::Text(s.clone()),
            Data::Error(e) => Self::Error(e.to_string()),
        })
    }
}

#[derive(Debug, PartialEq)]
struct Sheet {
    name: String,
    cells: Vec<(u32, u32, Value)>,
}

fn litchi_cells(input: &[u8]) -> Vec<Sheet> {
    let file = litchi::open_bytes(input).expect("XLSX opens");
    let book = file.workbook().unwrap();
    book.worksheets_iter()
        .map(|sheet| {
            let sheet = sheet.unwrap();
            Sheet {
                name: sheet.name().to_owned(),
                cells: sheet
                    .cells()
                    .filter_map(|cell| {
                        let cell = cell.unwrap();
                        Value::from_litchi(cell.value())
                            .map(|value| (cell.row(), cell.column(), value))
                    })
                    .collect(),
            }
        })
        .collect()
}

fn calamine_cells(input: &[u8]) -> Vec<Sheet> {
    let mut workbook: Xlsx<_> =
        open_workbook_from_rs(Cursor::new(input)).expect("XLSX opens in Calamine");
    workbook
        .sheet_names()
        .into_iter()
        .map(|name| {
            let range = workbook.worksheet_range(&name).unwrap();
            let (row, col) = range.start().unwrap_or_default();
            let cells = range
                .used_cells()
                .filter_map(|(r, c, v)| {
                    Value::from_calamine(v).map(|v| (row + r as u32 + 1, col + c as u32 + 1, v))
                })
                .collect();
            Sheet { name, cells }
        })
        .collect()
}

fn matched_xlsx(c: &mut Criterion) {
    let supplied = std::env::var_os("LITCHI_BENCH_XLSX")
        .map(|path| std::fs::read(path).expect("read XLSX benchmark input"));
    let mut inputs = vec![("autofilter", AUTOFILTER), ("formats", FORMATS)];
    if let Some(input) = supplied.as_deref() {
        inputs.push(("supplied", input));
    }
    for (name, input) in inputs {
        assert_eq!(
            litchi_cells(input),
            calamine_cells(input),
            "{name}: readers disagree on worksheet cells"
        );
        let mut group = c.benchmark_group(format!("matched_xlsx/{name}"));
        group.bench_function("litchi_open_cells", |bench| {
            bench.iter(|| black_box(litchi_cells(input)))
        });
        group.bench_function("calamine_open_cells", |bench| {
            bench.iter(|| black_box(calamine_cells(input)))
        });
        group.finish();
    }
}

criterion_group!(benches, matched_xlsx);
fn main() {
    let Some(mode) = std::env::var_os("LITCHI_BENCH_XLSX_MODE") else {
        benches();
        Criterion::default().configure_from_args().final_summary();
        return;
    };
    // For process high-water marks, read just one file with one reader.
    // Check equivalence separately so neither reader inherits the other's peak.
    let path = std::env::var_os("LITCHI_BENCH_XLSX").expect("set LITCHI_BENCH_XLSX");
    let input = std::fs::read(path).expect("read XLSX benchmark input");
    let sheets = match mode.to_str() {
        Some("litchi") => litchi_cells(&input),
        Some("calamine") => calamine_cells(&input),
        Some("check") => {
            let cells = litchi_cells(&input);
            assert!(
                cells == calamine_cells(&input),
                "readers disagree on worksheet cells"
            );
            cells
        },
        _ => panic!("LITCHI_BENCH_XLSX_MODE must be check, litchi or calamine"),
    };
    let count: usize = black_box(&sheets).iter().map(|s| s.cells.len()).sum();
    println!("{} sheets, {count} populated cells", sheets.len());
}
