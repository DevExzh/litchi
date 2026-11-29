//! Matched XLSX cell reads through Litchi and Calamine.

use std::hint::black_box;
use std::io::Cursor;

use calamine::{Reader, Xlsx, open_workbook_from_rs};
use criterion::{Criterion, criterion_group, criterion_main};

const INPUT: &[u8] = include_bytes!("../../../test-data/ooxml/xlsx/autofilter.xlsx");
const FIRST_SHEET_CELLS: &str = "/sheet[1]/cell";

fn litchi_cells() -> Vec<String> {
    let file = litchi::open_bytes(INPUT).expect("XLSX opens");
    file.query(FIRST_SHEET_CELLS)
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
}

fn calamine_cells() -> Vec<String> {
    let mut workbook: Xlsx<_> =
        open_workbook_from_rs(Cursor::new(INPUT)).expect("XLSX opens in Calamine");
    let range = workbook
        .worksheet_range_at(0)
        .expect("first XLSX sheet")
        .expect("XLSX range");
    range
        .rows()
        .flat_map(|row| row.iter().map(ToString::to_string))
        .filter(|text| !text.is_empty())
        .collect()
}

fn matched_xlsx(c: &mut Criterion) {
    // Validate the same first worksheet through both readers before timing.
    // The comparison must not silently include different sheet counts.
    let expected = litchi_cells();
    assert_eq!(
        expected,
        calamine_cells(),
        "readers disagree on cell values"
    );

    let mut group = c.benchmark_group("matched_xlsx");
    group.bench_function("litchi_open_cells", |bench| {
        bench.iter(|| black_box(litchi_cells().len()));
    });
    group.bench_function("calamine_open_cells", |bench| {
        bench.iter(|| black_box(calamine_cells().len()));
    });
    group.finish();
}

criterion_group!(benches, matched_xlsx);
criterion_main!(benches);
