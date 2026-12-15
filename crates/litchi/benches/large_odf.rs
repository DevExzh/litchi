//! Cold reads of the same OpenDocument content in flat and packaged form.

use criterion::{BatchSize, BenchmarkId, Criterion, Throughput, criterion_group, criterion_main};
use litchi::markdown::ToMarkdown;
use litchi_odf_common::flat::{Limits, Parts};
use std::{fmt::Write, hint::black_box};

fn generate(family: &str, count: usize) -> Vec<u8> {
    let mut xml = format!(
        r#"<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" office:mimetype="application/vnd.oasis.opendocument.{family}" office:version="1.3"><office:body><office:{family}>"#
    );
    match family {
        "spreadsheet" => {
            xml.push_str(r#"<table:table table:name="Data">"#);
            for first in (0..count).step_by(10) {
                xml.push_str("<table:table-row>");
                for i in first..first + 10 {
                    write!(xml, r#"<table:table-cell office:value-type="float" office:value="{i}"><text:p>{i}</text:p></table:table-cell>"#).unwrap();
                }
                xml.push_str("</table:table-row>");
            }
            xml.push_str("</table:table>");
        },
        "presentation" => {
            for first in (0..count).step_by(20) {
                write!(xml, r#"<draw:page draw:name="Page{first}">"#).unwrap();
                for i in first..first + 20 {
                    write!(xml, r#"<draw:frame draw:name="Box{i}"><draw:text-box><text:p>Text box {i}</text:p></draw:text-box></draw:frame>"#).unwrap();
                }
                xml.push_str("</draw:page>");
            }
        },
        "text" => {
            for i in 0..count {
                write!(
                    xml,
                    "<text:p>Paragraph {i} with <text:span>inline text</text:span>.</text:p>"
                )
                .unwrap();
            }
        },
        _ => unreachable!(),
    }
    write!(xml, "</office:{family}></office:body></office:document>").unwrap();
    xml.into_bytes()
}

fn run(c: &mut Criterion) {
    for (family, name, selector) in [
        ("spreadsheet", "ods", "cell"),
        ("presentation", "odp", "shape"),
        ("text", "odt", "p"),
    ] {
        for count in [1_000, 10_000] {
            let flat = generate(family, count);
            let limits = Limits::default();
            let package = Parts::split(&flat, &limits)
                .unwrap()
                .to_bytes(&limits)
                .unwrap();
            for (prefix, bytes) in [("", package), ("f", flat)] {
                let mut group = c.benchmark_group(format!("large/{prefix}{name}"));
                group.throughput(Throughput::Elements(count as u64));
                let mut measure = |operation: &str, read: &dyn Fn(&litchi::File)| {
                    group.bench_function(BenchmarkId::new(operation, count), |b| {
                        b.iter_batched(
                            || bytes.clone(),
                            |bytes| read(&litchi::open_bytes(bytes).unwrap()),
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
                measure("save", &|file| {
                    black_box(file.to_bytes().unwrap());
                });
                group.finish();
            }
        }
    }
}

criterion_group!(benches, run);
criterion_main!(benches);
