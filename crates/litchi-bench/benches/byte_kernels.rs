//! Slice operations shared by format detection and binary codecs.

use std::hint::black_box;

use criterion::{Criterion, Throughput, criterion_group, criterion_main};
use litchi_simd::{cmp, fmt, xor};

fn bytes(c: &mut Criterion) {
    let input: Vec<_> = (0..=u16::MAX).map(|i| i as u8).collect();
    let other: Vec<_> = input.iter().map(|&b| b & 0xfe).collect();
    let mut out = vec![0; input.len()];
    let mut group = c.benchmark_group("bytes");
    group.throughput(Throughput::Bytes(input.len() as u64));
    group.bench_function("equal", |b| {
        b.iter(|| cmp::simd_eq_u8(black_box(&input), black_box(&other), black_box(&mut out)))
    });
    group.bench_function("unequal", |b| {
        b.iter(|| cmp::simd_ne_u8(black_box(&input), black_box(&other), black_box(&mut out)))
    });
    out.fill(0);
    group.bench_function("zero", |b| b.iter(|| cmp::is_all_zero(black_box(&out))));
    group.bench_function("hex", |b| b.iter(|| fmt::hex_encode(black_box(&input))));
    group.bench_function("hex_lower", |b| {
        b.iter(|| fmt::hex_encode_lower(black_box(&input)))
    });
    group.bench_function("hex_separated", |b| {
        b.iter(|| fmt::format_hex_with_separator(black_box(&input), ":"))
    });
    let text = fmt::hex_encode(&input);
    group.throughput(Throughput::Bytes(text.len() as u64));
    group.bench_function("decode", |b| {
        b.iter(|| litchi_core::hex::decode(black_box(&text)).unwrap())
    });
    let key = [0xa5; 16];
    group.throughput(Throughput::Bytes(16));
    group.bench_function("xor16", |b| {
        b.iter(|| {
            xor::xor_16_bytes(
                black_box(&mut out[1..17]),
                black_box(&input[1..17]),
                black_box(&key),
            )
        })
    });
    group.throughput(Throughput::Bytes(32));
    group.bench_function("xor32", |b| {
        b.iter(|| xor::xor_32_bytes_inplace(black_box(&mut out[1..33]), black_box(&key)))
    });
    group.finish();
}

fn references(c: &mut Criterion) {
    let addresses: Vec<_> = (1..=4096_u32)
        .map(|i| (i * 251, (i * 37) % 16384 + 1))
        .collect();
    let render = |row, col| litchi_core::text_output::format_cell_reference(row, col, true, false);
    let mut group = c.benchmark_group("references");
    let output_bytes = addresses
        .iter()
        .map(|&(row, col)| render(row, col).len() as u64)
        .sum();
    group.throughput(Throughput::Bytes(output_bytes));
    group.bench_function("a1", |b| {
        b.iter(|| {
            for &(row, col) in black_box(&addresses) {
                black_box(render(row, col));
            }
        })
    });
    group.finish();
}

criterion_group!(benches, bytes, references);
criterion_main!(benches);
