//! XML text scans and the complete attribute audit, with generated inputs.

use std::hint::black_box;

use criterion::{Criterion, Throughput, criterion_group, criterion_main};
use litchi_core::xml::{escape_xml, unescape_xml};
use litchi_simd::xml_escape_positions;
use xml_minifier::audit::{Limits, verify_source};

fn scans(criterion: &mut Criterion) {
    for (label, input) in [
        ("short", "Revenue".to_owned()),
        ("plain", "international sales ".repeat(3277)),
        (
            "sparse",
            format!("{}&amp;", "naïve sales ".repeat(20)).repeat(256),
        ),
        ("dense", "&<>\"'".repeat(13107)),
    ] {
        let mut group = criterion.benchmark_group(format!("xml/{label}"));
        group.throughput(Throughput::Bytes(input.len() as u64));
        group.bench_function("positions", |b| {
            b.iter(|| {
                xml_escape_positions(black_box(input.as_bytes())).fold(0, usize::wrapping_add)
            })
        });
        group.bench_function("scalar_positions", |b| {
            b.iter(|| {
                black_box(input.as_bytes())
                    .iter()
                    .enumerate()
                    .filter_map(|(i, byte)| b"&<>\"'".contains(byte).then_some(i))
                    .fold(0, usize::wrapping_add)
            })
        });
        group.bench_function("escape", |b| b.iter(|| escape_xml(black_box(&input))));
        group.bench_function("unescape", |b| b.iter(|| unescape_xml(black_box(&input))));
        group.finish();
    }

    let mut group = criterion.benchmark_group("xml/audit");
    for (label, attributes) in [
        ("single", r#"r="A1""#),
        ("distinct", r#"r="A1" s="2" t="s""#),
        ("collision", r#"ab="A1" cb="2""#),
    ] {
        let xml = format!("<row>{}</row>", format!("<c {attributes}/>").repeat(4096));
        let input = xml.as_bytes();
        let limits = Limits::default();
        assert!(verify_source(input, limits).is_ok());
        group.throughput(Throughput::Bytes(input.len() as u64));
        group.bench_function(label, |b| {
            b.iter(|| verify_source(black_box(input), limits).unwrap())
        });
    }
    group.finish();
}

criterion_group!(benches, scans);
criterion_main!(benches);
