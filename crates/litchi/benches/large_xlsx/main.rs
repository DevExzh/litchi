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
    group.finish();
}

criterion_group!(benches, run);
criterion_main!(benches);
