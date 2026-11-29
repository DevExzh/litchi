# Benchmarks

The repository contains two benchmark targets.

- `litchi` measures detection, opening, reading, editing, batching, saving,
  and round trips over generated documents. `LITCHI_BENCH_FORMATS` selects
  formats, `LITCHI_BENCH_SIZES` selects the generated element counts, and
  `LITCHI_BENCH_OPS` selects batch lengths.
- `litchi-bench` compares the facade and independent readers on the same
  fixture bytes and the same semantic output. It is a non-publishable
  workspace package. The DOCX comparison uses the `litchi-docx` leaf crate.
  The XLSX comparison uses Calamine 0.38.0.

Run a small local smoke benchmark with the same settings used by CI.

```sh
cargo bench -p litchi-bench --bench matched_docx -- \
  --sample-size 10 --warm-up-time 0.1 --measurement-time 0.1
```

Run the independent XLSX comparison.

```sh
cargo bench -p litchi-bench --bench matched_xlsx -- \
  --sample-size 10 --warm-up-time 0.1 --measurement-time 0.1
```

Run the generated workload suite for selected formats.

```sh
LITCHI_BENCH_FORMATS=docx,xlsx LITCHI_BENCH_SIZES=100,1000 \
LITCHI_BENCH_OPS=1000 cargo bench -p litchi --features docx,xlsx \
  --bench unified
```

The tables and plots below are pinned local runs. The process was pinned to
CPU 0, used generated inputs for the unified suite, and used
`test-data/ooxml/docx/comment.docx` for the matched DOCX comparison. Times are
Criterion medians or the probe's elapsed wall time, in milliseconds unless
shown otherwise. Results from different format families are directional because
their packages and semantic models have different sizes.

| Workload | Input | Median |
| --- | --- | ---: |
| Keynote `batch_add` | 100 shapes, n=100, one native commit | 21.1 ms |
| Keynote `batch_add` | 1,000 shapes, n=100, one native commit | 862 ms |
| DOC `batch_set` | 20 paragraphs, n=100, one native commit | 2.85 ms |
| ODG `batch_set` | 20 shapes, n=100, one native commit | 7.89 ms |
| ODC `batch_set` | 20 series, n=100, one native commit | 0.75 ms |
| ODB `batch_set` | 20 queries, n=100, one native commit | 2.65 ms |
| DOC `batch_add` | 20 paragraphs, n=100, 20 native commits | 9.3 ms |
| ODG `batch_add` | 20 shapes, n=100, 20 native commits | 29.6 ms |
| ODC `batch_add` | 20 series, n=100, 20 native commits | 16.5 ms |
| ODB `batch_add` | 20 queries, n=100, 20 native commits | 7.1 ms |
| Facade DOCX open plus text | 2,344-byte fixture | 52.2 µs |
| Leaf DOCX open plus text | 2,344-byte fixture | 71.2 µs |
| Litchi XLSX open plus cells | 3,053-byte fixture | 131.2 µs |
| Calamine XLSX open plus cells | 3,053-byte fixture | 54.5 µs |

The scaling sweep below used the same generated inputs, CPU pinning, and ten
Criterion samples for every point. The operation count was 100 unless shown
otherwise.

| Workload | n=100 | n=1000 |
| --- | ---: | ---: |
| Keynote `batch_set` | 47.4 ms | 818.7 ms |
| Keynote `batch_add` | 21.1 ms | 862 ms |
| DOC `batch_set` | 17.5 ms | 1.09 s |
| ODG `batch_set` | 35.9 ms | 348 ms |
| ODC `batch_set` | 0.782 ms | 6.60 ms |
| ODB `batch_set` | 12.4 ms | 109 ms |
| DOC `batch_add` | 78.2 ms | skipped by the format's operation limit |
| ODG `batch_add` | 203 ms | 1.35 s |
| ODC `batch_add` | 112 ms | 705 ms |
| ODB `batch_add` | 47.3 ms | 300 ms |

The Keynote batch-add implementation now counts staged drawable ordinals in an
indexed counter and verifies the final slide inventory once per affected slide.
On the pinned CPU-0 run, 100 operations fell from 63.7 ms to 21.1 ms and 1,000
operations fell from 3.19 s to 862 ms. The n=1000 case was not run because the
generated document exceeded its semantic limit.

DOC paragraph replacements use the same native edit and now apply deferred
text changes in descending paragraph order. The paired run moved from 19.2 ms
to 17.6 ms at n=100 and from 1.135 s to 1.095 s at n=1000, with 100 property
sets in each case. The remaining cost is native piece-table publication.
The DOC n=1000 structural case was also refused by its operation limit. These
refusals are reported by the benchmark runner instead of being timed as
successful operations.

The Keynote batch path stages consecutive drawable additions in one leaf
transaction. Structural additions in DOC and the ODF object formats retain one
leaf commit per item, so their totals are not used as a cross-family ranking.
The ODF set-batch path interns repeated property families and keeps one native
commit for each set batch. The post-change set-batch run is shown above. Its
small differences from the earlier run are within normal local noise.

![Keynote batch-add timings](benchmarks/keynote-batch.svg)

![Matched DOCX facade and leaf timings](benchmarks/matched-docx.svg)

![Matched XLSX Litchi and Calamine timings](benchmarks/matched-xlsx.svg)

![Object-format structural-add timings](benchmarks/object-add.svg)

The benchmark code is intentionally small and uses no corpus captures or
generated binaries. Criterion's normal report output remains under `target/`
and is not part of the repository.
