//! Matched DOCX operations through the facade and its leaf crate.
//!
//! Both paths receive the same immutable fixture bytes and perform detection,
//! opening, and main-story text extraction. The leaf path omits facade
//! dispatch so the benchmark separates those costs from the shared parser.

use std::hint::black_box;

use criterion::{Criterion, criterion_group, criterion_main};

const INPUT: &[u8] = include_bytes!("../../../test-data/ooxml/docx/comment.docx");

fn matched_docx(c: &mut Criterion) {
    let mut group = c.benchmark_group("matched_docx");
    group.bench_function("facade_open_text", |bench| {
        bench.iter(|| {
            let file = litchi::open_bytes(black_box(INPUT)).expect("DOCX opens");
            black_box(file.text().expect("DOCX text").len());
        });
    });
    group.bench_function("leaf_open_text", |bench| {
        bench.iter(|| {
            let package = litchi_docx::Package::from_bytes(black_box(INPUT)).expect("DOCX opens");
            black_box(
                package
                    .document()
                    .expect("DOCX document")
                    .text()
                    .expect("DOCX text")
                    .len(),
            );
        });
    });
    group.finish();
}

criterion_group!(benches, matched_docx);
criterion_main!(benches);
