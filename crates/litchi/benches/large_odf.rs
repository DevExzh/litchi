//! Cold reads and filtered queries on flat and packaged OpenDocument files.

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
                    "<text:p>Paragraph {i} <text:span>One</text:span><text:span>two</text:span><text:span>three</text:span><text:span>four</text:span>.</text:p>"
                )
                .unwrap();
            }
        },
        _ => unreachable!(),
    }
    write!(xml, "</office:{family}></office:body></office:document>").unwrap();
    xml.into_bytes()
}

fn styled_paragraphs(count: usize) -> Vec<u8> {
    let mut xml = String::from(
        r#"<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" office:mimetype="application/vnd.oasis.opendocument.text" office:version="1.3"><office:automatic-styles>"#,
    );
    for (name, align, weight) in [("P1", "center", "bold"), ("P2", "left", "normal")] {
        write!(xml, r#"<style:style style:name="{name}" style:family="paragraph" style:parent-style-name="Common"><style:paragraph-properties fo:text-align="{align}" fo:margin-left="2cm"/><style:text-properties fo:font-weight="{weight}" fo:font-style="italic"/></style:style>"#).unwrap();
    }
    xml.push_str("</office:automatic-styles><office:body><office:text>");
    for i in 0..count {
        xml.push_str(if i % 2 == 0 {
            r#"<text:p text:style-name="P1">ordinary</text:p>"#
        } else {
            r#"<text:p text:style-name="P2">other</text:p>"#
        });
    }
    xml.push_str("</office:text></office:body></office:document>");
    xml.into_bytes()
}

/// Exhaust matches without serializing them. Measure each selector both
/// with a fresh open and on an already indexed document.
fn filtered_queries(c: &mut Criterion) {
    for count in [1_000, 10_000] {
        let flat = styled_paragraphs(count);
        let limits = Limits::default();
        let package = Parts::split(&flat, &limits)
            .unwrap()
            .to_bytes(&limits)
            .unwrap();
        for (name, bytes) in [("odt", package), ("fodt", flat)] {
            let mut group = c.benchmark_group(format!("large/{name}"));
            group.throughput(Throughput::Elements(count as u64));
            let file = litchi::open_bytes(bytes.clone()).unwrap();
            for (key, selector) in [
                ("align", "p[align=center]"),
                ("bold", "p[bold=true]"),
                ("text", "p[text=ordinary]"),
                ("align_bold", "p[align=center][bold=true]"),
                ("bold_italic", "p[bold=true][italic=true]"),
            ] {
                let query = |file: &litchi::File| {
                    let mut matches = 0;
                    for node in file.query(selector).unwrap() {
                        black_box(node.unwrap());
                        matches += 1;
                    }
                    assert_eq!(matches, count / 2);
                };
                query(&file);
                group.bench_function(BenchmarkId::new(format!("filter_{key}"), count), |b| {
                    b.iter(|| query(&file));
                });
                group.bench_function(BenchmarkId::new(format!("filter_{key}_cold"), count), |b| {
                    b.iter_batched(
                        || bytes.clone(),
                        |input| query(&litchi::open_bytes(input).unwrap()),
                        BatchSize::LargeInput,
                    );
                });
            }
            for (op, limit) in [("first", 1), ("all", usize::MAX)] {
                group.bench_function(BenchmarkId::new(op, count), |b| {
                    b.iter(|| {
                        let mut paragraphs = 0;
                        for node in file.query("p").unwrap() {
                            let node = node.unwrap();
                            for prop in node.view().format().unwrap().take(limit) {
                                black_box(prop);
                            }
                            paragraphs += 1;
                        }
                        assert_eq!(paragraphs, count);
                    });
                });
            }
            group.finish();
        }
    }
}

/// Fail after the last row, either at EOF or on a second misplaced body.
fn invalid_spreadsheet(flat: bool, truncate: bool) -> Vec<u8> {
    use std::io::{Cursor, Write};
    use zip::{CompressionMethod, ZipWriter, write::SimpleFileOptions};

    const MIME: &str = "application/vnd.oasis.opendocument.spreadsheet";
    let root = if flat { "document" } else { "document-content" };
    let mut xml = format!(
        r#"<office:{root} xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0""#
    );
    if flat {
        write!(xml, r#" office:mimetype="{MIME}""#).unwrap();
    }
    xml.push_str(r#"><office:body><office:spreadsheet><table:table table:name="Sheet1">"#);
    let cells = "<table:table-cell/>".repeat(10);
    xml.push_str(&format!("<table:table-row>{cells}</table:table-row>").repeat(12_000));
    if !truncate {
        write!(
            xml,
            "</table:table><office:body/></office:spreadsheet></office:body></office:{root}>"
        )
        .unwrap();
    }
    if flat {
        return xml.into_bytes();
    }
    let mut zip = ZipWriter::new(Cursor::new(Vec::new()));
    let stored = SimpleFileOptions::default().compression_method(CompressionMethod::Stored);
    zip.start_file("mimetype", stored).unwrap();
    zip.write_all(MIME.as_bytes()).unwrap();
    zip.start_file(
        "content.xml",
        stored.compression_method(CompressionMethod::Deflated),
    )
    .unwrap();
    zip.write_all(xml.as_bytes()).unwrap();
    zip.start_file("META-INF/manifest.xml", stored).unwrap();
    write!(zip, r#"<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"><manifest:file-entry manifest:full-path="/" manifest:media-type="{MIME}"/><manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/></manifest:manifest>"#).unwrap();
    zip.finish().unwrap().into_inner()
}

fn late_failures(c: &mut Criterion) {
    for (name, flat) in [("ods", false), ("fods", true)] {
        let mut group = c.benchmark_group(format!("large/{name}"));
        for (operation, truncate) in [("truncated", true), ("misplaced_body", false)] {
            let bytes = invalid_spreadsheet(flat, truncate);
            group.bench_function(BenchmarkId::new(operation, 120_000), |b| {
                b.iter_batched(
                    || bytes.clone(),
                    |input| black_box(litchi::open_bytes(input).unwrap_err()),
                    BatchSize::LargeInput,
                );
            });
        }
        group.finish();
    }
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
                group.finish();
            }
        }
    }
}

criterion_group!(benches, run, filtered_queries, late_failures);
criterion_main!(benches);
