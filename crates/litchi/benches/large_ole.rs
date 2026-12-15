//! Cold reads and conversion of generated binary Word and PowerPoint files.

use criterion::{BatchSize, BenchmarkId, Criterion, Throughput, criterion_group, criterion_main};
use litchi::FileFormat;
use litchi::markdown::ToMarkdown;
use std::hint::black_box;

fn document(count: usize) -> Vec<u8> {
    let mut builder = litchi::doc::Builder::new();
    for i in 0..count {
        builder
            .add_paragraph(&format!(
                "Paragraph {i} with ordinary text and Unicode 日本語."
            ))
            .unwrap();
    }
    builder.build().unwrap().to_bytes().unwrap()
}

fn presentation(count: usize) -> Vec<u8> {
    let mut builder = litchi::ppt::Builder::new();
    for first in (0..count).step_by(20) {
        let slide = builder.add_slide().unwrap();
        for i in first..count.min(first + 20) {
            let y = 20 + (i - first) as i32 * 200;
            builder
                .add_textbox(slide, 20, y, 4000, 180, &format!("Text box {i} 日本語"))
                .unwrap();
        }
    }
    builder.build().unwrap().to_bytes().unwrap()
}

fn run(c: &mut Criterion) {
    for (name, generate, selector, targets) in [
        (
            "doc",
            document as fn(usize) -> Vec<u8>,
            "p",
            &[FileFormat::Docx, FileFormat::Odt, FileFormat::Rtf][..],
        ),
        ("ppt", presentation, "shape", &[FileFormat::Pptx][..]),
    ] {
        let mut group = c.benchmark_group(format!("large/{name}"));
        for count in [1_000, 10_000] {
            let bytes = generate(count);
            group.throughput(Throughput::Elements(count as u64));
            let mut measure = |operation: &str, read: &dyn Fn(&litchi::File)| {
                group.bench_function(BenchmarkId::new(operation, count), |b| {
                    b.iter_batched(
                        || bytes.clone(),
                        |bytes| {
                            let file = litchi::open_bytes(bytes).unwrap();
                            read(&file);
                        },
                        BatchSize::LargeInput,
                    );
                });
            };
            measure("open", &|file| {
                black_box(file);
            });
            measure("text", &|file| {
                black_box(file.text().unwrap());
            });
            measure("markdown", &|file| {
                black_box(file.to_markdown().unwrap());
            });
            measure("metadata", &|file| {
                black_box(file.metadata().unwrap());
            });
            measure("query", &|file| {
                let mut matches = 0;
                for node in file.query(selector).unwrap() {
                    black_box(node.unwrap());
                    matches += 1;
                }
                assert_eq!(matches, count);
            });
            measure("query_json", &|file| {
                let mut json = vec![b'['];
                let mut matches = 0;
                for node in file.query(selector).unwrap() {
                    if matches != 0 {
                        json.push(b',');
                    }
                    serde_json::to_writer(&mut json, &node.unwrap().view()).unwrap();
                    matches += 1;
                }
                json.push(b']');
                assert_eq!(matches, count);
                black_box(json);
            });
            measure("save", &|file| {
                black_box(file.to_bytes().unwrap());
            });
            for &target in targets {
                measure(&format!("to_{target:?}").to_lowercase(), &|file| {
                    black_box(file.convert_to(target).unwrap());
                });
            }
        }
        group.finish();
    }
}

criterion_group!(benches, run);
criterion_main!(benches);
