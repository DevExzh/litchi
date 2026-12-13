//! Scaling of source-backed OOXML operations on generated packages.

mod input;

use criterion::{BatchSize, BenchmarkId, Criterion, Throughput, criterion_group, criterion_main};
use litchi::{BatchItem, BatchMode, FileFormat, Key, NewNode, Props};
use std::hint::black_box;

/// Spread the edits through the source, including the last paragraph, cell or shape.
fn edits(format: FileFormat, count: usize, append: bool) -> Vec<BatchItem<'static>> {
    (0..100)
        .map(|i| {
            let index = 1 + i * (count - 1) / 99;
            if append {
                let mut item = BatchItem::new("add");
                item.parent = Some("/body".into());
                item.kind = Some("paragraph".into());
                item.props = Some(Props::from_wire([(
                    "text",
                    format!("Inserted paragraph {i}"),
                )]));
                return item;
            }
            let mut item = BatchItem::new("set");
            let (path, key) = match format {
                FileFormat::Docx => (format!("/body/p[{index}]"), "text"),
                FileFormat::Xlsx => {
                    let sheet = (index - 1) / input::CELLS_PER_SHEET + 1;
                    let row = (index - 1) % input::CELLS_PER_SHEET + 1;
                    (format!("/sheet[{sheet}]/A{row}"), "value")
                },
                FileFormat::Pptx => {
                    let slides = count.div_ceil(input::SHAPES_PER_SLIDE);
                    let (slide, shape) = if slides <= 10 {
                        (
                            (index - 1) / input::SHAPES_PER_SLIDE + 1,
                            (index - 1) % input::SHAPES_PER_SLIDE + 1,
                        )
                    } else {
                        // Keep one atomic edit within the native changed-slide limit.
                        (
                            1 + (i / 10) * (slides - 1) / 9,
                            1 + (i % 10) * (input::SHAPES_PER_SLIDE - 1) / 9,
                        )
                    };
                    (format!("/slide[{slide}]/shape[{shape}]"), "text")
                },
                _ => unreachable!(),
            };
            item.path = Some(path.into());
            item.props = Some(Props::from_wire([(key, format!("Edited value {i}"))]));
            item
        })
        .collect()
}

fn run(c: &mut Criterion) {
    for (format, name, selector) in [
        (FileFormat::Docx, "docx", "paragraph"),
        (FileFormat::Xlsx, "xlsx", "cell"),
        (FileFormat::Pptx, "pptx", "slide > shape"),
    ] {
        let mut group = c.benchmark_group(format!("large/{name}"));
        group.sample_size(10);
        for count in [1_000, 10_000, 100_000] {
            let bytes = input::generate(format, count);
            let file = litchi::open_bytes(bytes.clone()).unwrap();
            group.throughput(Throughput::Bytes(bytes.len() as u64));
            group.bench_function(BenchmarkId::new("open", count), |b| {
                b.iter_batched(
                    || bytes.clone(),
                    |bytes| black_box(litchi::open_bytes(bytes).unwrap()),
                    BatchSize::PerIteration,
                );
            });
            group.throughput(Throughput::Elements(count as u64));
            let query = |file: &litchi::File| {
                let matched = file
                    .query(selector)
                    .unwrap()
                    .try_fold(0, |n, node| node.map(|_| n + 1))
                    .unwrap();
                assert_eq!(matched, count);
                black_box(matched)
            };
            group.bench_function(BenchmarkId::new("query", count), |b| {
                b.iter(|| query(&file));
            });
            if format == FileFormat::Docx {
                let open = || litchi::open_bytes(bytes.clone()).unwrap();
                group.bench_function(BenchmarkId::new("query_cold", count), |b| {
                    b.iter_batched_ref(open, |file| query(file), BatchSize::PerIteration);
                });
                group.bench_function(BenchmarkId::new("text", count), |b| {
                    b.iter_batched_ref(open, |file| file.text().unwrap(), BatchSize::PerIteration);
                });
                #[cfg(feature = "markdown")]
                group.bench_function(BenchmarkId::new("markdown", count), |b| {
                    use litchi::markdown::ToMarkdown as _;
                    b.iter_batched_ref(
                        open,
                        |file| file.to_markdown().unwrap(),
                        BatchSize::PerIteration,
                    );
                });
                group.throughput(Throughput::Elements(1));
                group.bench_function(BenchmarkId::new("metadata", count), |b| {
                    b.iter_batched_ref(
                        open,
                        |file| file.metadata().unwrap(),
                        BatchSize::PerIteration,
                    );
                });
            }
            let sets = edits(format, count, false);
            group.throughput(Throughput::Elements(sets.len() as u64));
            group.bench_function(BenchmarkId::new("set_100", count), |b| {
                b.iter(|| black_box(file.batch(&sets, BatchMode::Atomic).unwrap()));
            });
            if format == FileFormat::Pptx {
                group.throughput(Throughput::Elements(count as u64));
                group.bench_function(BenchmarkId::new("text", count), |b| {
                    b.iter(|| black_box(file.text().unwrap()));
                });
                let shape = NewNode::wire("shape")
                    .prop(Key::wire("width"), "2in")
                    .prop(Key::wire("height"), "1in")
                    .prop(Key::wire("text"), "Added text box");
                let parent = "/slide[1]";
                group.throughput(Throughput::Elements(1));
                group.bench_function(BenchmarkId::new("add", count), |b| {
                    b.iter(|| black_box(file.add(parent, shape.clone()).unwrap()));
                });
                group.throughput(Throughput::Elements(100));
                group.bench_function(BenchmarkId::new("add_100_separate", count), |b| {
                    b.iter(|| {
                        let mut edited = file.clone();
                        for _ in 0..100 {
                            edited = edited.add(parent, shape.clone()).unwrap().file;
                        }
                        black_box(edited)
                    });
                });
                let mut add = BatchItem::new("add");
                add.parent = Some(parent.into());
                add.kind = Some("shape".into());
                add.props = Some(shape.props().clone());
                let adds = vec![add; 100];
                group.bench_function(BenchmarkId::new("add_100_atomic", count), |b| {
                    b.iter(|| black_box(file.batch(&adds, BatchMode::Atomic).unwrap()));
                });
            }
            if format == FileFormat::Docx {
                group.bench_function(BenchmarkId::new("append_100_separate", count), |b| {
                    b.iter(|| {
                        let mut edited = file.clone();
                        for index in 0..100 {
                            let node = NewNode::wire("paragraph")
                                .prop(Key::wire("text"), format!("Inserted paragraph {index}"));
                            edited = edited.add("/body", node).unwrap().file;
                        }
                        black_box(edited)
                    });
                });
                let adds = edits(format, count, true);
                group.bench_function(BenchmarkId::new("append_100", count), |b| {
                    b.iter(|| black_box(file.batch(&adds, BatchMode::Atomic).unwrap()));
                });
            }
            let edited = file
                .batch(&sets[..1], BatchMode::Atomic)
                .unwrap()
                .into_file();
            group.throughput(Throughput::Bytes(bytes.len() as u64));
            group.bench_function(BenchmarkId::new("save", count), |b| {
                b.iter(|| black_box(edited.to_bytes().unwrap()));
            });
            if format == FileFormat::Pptx {
                group.bench_function(BenchmarkId::new("save_reopen", count), |b| {
                    b.iter(|| black_box(litchi::open_bytes(edited.to_bytes().unwrap()).unwrap()));
                });
            }
        }
        group.finish();
    }
}

criterion_group!(benches, run);
criterion_main!(benches);
