//! Matched all-worksheet cell reads through Litchi and Calamine.

use std::hint::black_box;
use std::io::Cursor;

use calamine::{Reader, Xlsx, open_workbook_from_rs};
use criterion::{Criterion, criterion_group, criterion_main};

const FIXTURE: &[u8] = include_bytes!("../../../test-data/ooxml/xlsx/autofilter.xlsx");

fn litchi_cells(input: &[u8]) -> Vec<Vec<String>> {
    let file = litchi::open_bytes(input).expect("XLSX opens");
    let sheets = file.workbook().unwrap().worksheet_count().unwrap();
    (1..=sheets)
        .map(|index| {
            file.query(format!("/sheet[{index}]/cell").as_str())
                .expect("XLSX cell query")
                .map(|node| {
                    node.expect("XLSX cell")
                        .view()
                        .text()
                        .expect("XLSX cell text")
                        .map_or_else(String::new, |text| text.into_owned())
                })
                .filter(|text| !text.is_empty())
                .collect()
        })
        .collect()
}

fn calamine_cells(input: &[u8]) -> Vec<Vec<String>> {
    let mut workbook: Xlsx<_> =
        open_workbook_from_rs(Cursor::new(input)).expect("XLSX opens in Calamine");
    (0..workbook.sheet_names().len())
        .map(|index| {
            let range = workbook
                .worksheet_range_at(index)
                .unwrap()
                .expect("XLSX range");
            range
                .rows()
                .flat_map(|row| row.iter().map(ToString::to_string))
                .filter(|text| !text.is_empty())
                .collect()
        })
        .collect()
}

fn matched_xlsx(c: &mut Criterion) {
    let supplied = std::env::var_os("LITCHI_BENCH_XLSX")
        .map(|path| std::fs::read(path).expect("read XLSX benchmark input"));
    let input = supplied.as_deref().unwrap_or(FIXTURE);
    assert_eq!(
        litchi_cells(input),
        calamine_cells(input),
        "readers disagree on cell values"
    );

    let mut group = c.benchmark_group("matched_xlsx");
    group.bench_function("litchi_open_cells", |bench| {
        bench.iter(|| black_box(litchi_cells(input)));
    });
    group.bench_function("calamine_open_cells", |bench| {
        bench.iter(|| black_box(calamine_cells(input)));
    });
    group.finish();
}

criterion_group!(benches, matched_xlsx);
criterion_main!(benches);
