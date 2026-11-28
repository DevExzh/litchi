# Benchmarks

The repository contains two benchmark targets.

- `litchi` measures detection, opening, reading, editing, batching, saving,
  and round trips over generated documents. `LITCHI_BENCH_FORMATS` selects
  formats, `LITCHI_BENCH_SIZES` selects the generated element counts, and
  `LITCHI_BENCH_OPS` selects batch lengths.
- `litchi-bench` compares the facade and a leaf crate on the same DOCX bytes
  and the same open-plus-text operation. It is a non-publishable workspace
  package.

Run a small local smoke benchmark with the same settings used by CI.

```sh
cargo bench -p litchi-bench --bench matched_docx -- \
  --sample-size 10 --warm-up-time 0.1 --measurement-time 0.1
```

Run the generated workload suite for selected formats.

```sh
LITCHI_BENCH_FORMATS=docx,xlsx LITCHI_BENCH_SIZES=100,1000 \
LITCHI_BENCH_OPS=1000 cargo bench -p litchi --features docx,xlsx \
  --bench unified
```

The tables and plots below are one pinned local run. The process was pinned to
CPU 0, used generated inputs for the unified suite, and used
`test-data/ooxml/docx/comment.docx` for the matched DOCX comparison. Times are
Criterion medians or the probe's elapsed wall time, in milliseconds unless
shown otherwise. Results from different format families are directional because
their packages and semantic models have different sizes.

| Workload | Input | Median |
| --- | --- | ---: |
| Keynote `batch_add` | 20 shapes, n=10, one native commit | 2.3 ms |
| Keynote `batch_add` | 20 shapes, n=100, one native commit | 10.2 ms |
| DOC `batch_add` | 20 paragraphs, n=100, 20 native commits | 8.9 ms |
| ODG `batch_add` | 20 shapes, n=100, 20 native commits | 28.7 ms |
| ODC `batch_add` | 20 series, n=100, 20 native commits | 14.3 ms |
| ODB `batch_add` | 20 queries, n=100, 20 native commits | 6.2 ms |
| Facade DOCX open plus text | 2,344-byte fixture | 52.2 µs |
| Leaf DOCX open plus text | 2,344-byte fixture | 71.2 µs |

The Keynote batch path stages consecutive drawable additions in one leaf
transaction. Structural additions in DOC and the ODF object formats retain one
leaf commit per item, so their totals are not used as a cross-family ranking.

![Keynote batch-add timings](benchmarks/keynote-batch.svg)

![Matched DOCX facade and leaf timings](benchmarks/matched-docx.svg)

![Object-format structural-add timings](benchmarks/object-add.svg)

The benchmark code is intentionally small and uses no corpus captures or
generated binaries. Criterion's normal report output remains under `target/`
and is not part of the repository.
