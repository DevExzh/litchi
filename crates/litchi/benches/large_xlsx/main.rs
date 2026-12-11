//! Scale the same sparse edits across increasingly large workbooks.

mod input;
mod workload;

use criterion::{BatchSize, BenchmarkId, Criterion, criterion_group, criterion_main};
use litchi::{
    BatchMode,
    sheet::{Cell as _, Worksheet as _},
};
use std::hint::black_box;

fn run(c: &mut Criterion) {
    let mut group = c.benchmark_group("large/xlsx");
    group.sample_size(10);
    for count in [10_000, 100_000, 1_000_000] {
        let bytes = input::generate(count);
        let file = litchi::open_bytes(bytes.clone()).unwrap();
        let edits = workload::edits(count);
        group.bench_function(BenchmarkId::new("open", count), |b| {
            b.iter_batched(
                || bytes.clone(),
                |input| black_box(litchi::open_bytes(input).unwrap()),
                BatchSize::PerIteration,
            );
        });
        group.bench_function(BenchmarkId::new("read_all", count), |b| {
            b.iter_batched(
                || litchi::open_bytes(bytes.clone()).unwrap(),
                |file| {
                    let workbook = file.workbook().unwrap();
                    let mut cells = 0;
                    for sheet in workbook.worksheets_iter() {
                        for cell in sheet.unwrap().cells() {
                            black_box(cell.unwrap().value());
                            cells += 1;
                        }
                    }
                    assert_eq!(cells, count);
                },
                BatchSize::PerIteration,
            );
        });
        group.bench_function(BenchmarkId::new("single_set", count), |b| {
            b.iter(|| black_box(workload::chained(&file, &edits[49..50])));
        });
        group.bench_function(BenchmarkId::new("cold_single_set", count), |b| {
            b.iter_batched(
                || litchi::open_bytes(bytes.clone()).unwrap(),
                |file| black_box(workload::chained(&file, &edits[..1])),
                BatchSize::PerIteration,
            );
        });
        group.bench_function(BenchmarkId::new("different_row_single_set", count), |b| {
            let mut i = 0;
            b.iter(|| {
                let item = std::slice::from_ref(&edits[i]);
                i = (i + 1) % edits.len();
                black_box(workload::chained(&file, item))
            });
        });
        group.bench_function(BenchmarkId::new("chained_100", count), |b| {
            b.iter(|| black_box(workload::chained(&file, &edits)));
        });
        group.bench_function(BenchmarkId::new("transaction_100", count), |b| {
            b.iter(|| black_box(workload::transaction(&file, &edits)));
        });
        group.bench_function(BenchmarkId::new("batch_100", count), |b| {
            b.iter(|| black_box(file.batch(&edits, BatchMode::Atomic).unwrap()));
        });
        let edited = workload::chained(&file, &edits[49..50]);
        group.bench_function(BenchmarkId::new("save", count), |b| {
            b.iter(|| black_box(edited.to_bytes().unwrap()));
        });
        group.bench_function(BenchmarkId::new("save_reopen", count), |b| {
            b.iter(|| black_box(litchi::open_bytes(edited.to_bytes().unwrap()).unwrap()));
        });
    }
    for count in [111_109, 111_110, 190_000, 200_000, 1_000_000] {
        let file = litchi::open_bytes(input::generate_with_sheet_size(count, count)).unwrap();
        let admissible = 5 + 2 * count.div_ceil(workload::COLUMNS) + 5 * count <= 1_000_000;
        let operation = if admissible {
            "single_sheet_set"
        } else {
            "single_sheet_limit"
        };
        group.bench_function(BenchmarkId::new(operation, count), |b| {
            b.iter(|| {
                let edit = file.set(
                    "/sheet[1]/A5001",
                    litchi::Props::from_wire([("value", "edited")]),
                );
                assert_eq!(edit.is_ok(), admissible);
                black_box(edit)
            });
        });
    }
    for count in [10_000, 100_000] {
        let file = litchi::open_bytes(input::producer_workbook(count)).unwrap();
        group.bench_function(BenchmarkId::new("producer_single_set", count), |b| {
            b.iter(|| {
                black_box(
                    file.set(
                        "/sheet[1]/A500",
                        litchi::Props::from_wire([("value", "edited")]),
                    )
                    .unwrap(),
                )
            });
        });
    }
    group.finish();
}

criterion_group!(benches, run);
criterion_main!(benches);
