# Benchmarks

The repository contains benchmarks in two workspace packages.

- `litchi` measures detection, opening, reading, editing, batching, saving,
  and round trips over generated documents. `LITCHI_BENCH_FORMATS` selects
  formats, `LITCHI_BENCH_SIZES` selects the generated element counts, and
  `LITCHI_BENCH_OPS` selects batch lengths.
- The `large_ooxml` target in `litchi` measures open, a full query, an atomic
  batch of 100 edits, and saving an edited file. It generates DOCX body
  paragraphs, XLSX worksheet cells and PPTX text boxes at 1,000, 10,000 and
  100,000 elements. Each worksheet holds up to 10,000 cells and each slide
  holds up to 1,000 shapes. The presentation edit spans up to ten slides.
  For PPTX, the suite also measures full text extraction, one text-box add,
  100 text-box adds to the first slide through separate calls and an atomic
  batch, and saving and reopening an edited deck. Use the Criterion filter
  `large/pptx/` to select these workloads.
  DOCX also measures 100 successive paragraph appends through separate
  `File::add` calls. Input generation happens outside the timed operations.
- `litchi-bench` compares the facade and independent readers on the same
  fixture bytes and the same semantic output. It is a non-publishable
  workspace package. The DOCX comparison uses the `litchi-docx` leaf crate.
  The XLSX comparison uses Calamine 0.38.0.

Run a small local smoke benchmark with the same settings used by CI.

```sh
cargo bench -p litchi-bench --bench matched_docx -- \
  --sample-size 10 --warm-up-time 0.1 --measurement-time 0.1
```

Run the independent XLSX comparison on `autofilter.xlsx` and `formats.xlsx`.
Set `LITCHI_BENCH_XLSX` to include another workbook. Both readers return the
sheet name, coordinates and typed values of populated cells on every worksheet.

```sh
cargo bench -p litchi-bench --bench matched_xlsx -- \
  --sample-size 10 --warm-up-time 0.1 --measurement-time 0.1
```

To measure peak RSS for a whole XLSX workbook, build the benchmark and set
`bench` to the executable path printed by Cargo. Check the values first, then
run each reader in a fresh process. Each worker collects the same typed cells
as the Criterion benchmark, including cached formula results and date serials.

```sh
cargo bench -p litchi-bench --bench matched_xlsx --no-run
export LITCHI_BENCH_XLSX=test-data/ooxml/xlsx/formats.xlsx
LITCHI_BENCH_XLSX_MODE=check "$bench"
LITCHI_BENCH_XLSX_MODE=litchi /usr/bin/time -v "$bench"
LITCHI_BENCH_XLSX_MODE=calamine /usr/bin/time -v "$bench"
```

Measure whole-workbook XLSB reads in separate processes. Generate an input
with 10000, 100000 or 1000000 cells, or use a tracked workbook such as
`test-data/ooxml/xlsb/sample.xlsb`. The check compares worksheet names,
absolute coordinates and typed nonblank values, including stored formula
results and raw date serials. The Litchi worker opens a
`litchi::xlsb::SourceBackedWorkbook` and calls `visit_cached_values` on
each worksheet. The Calamine worker uses `Xlsb::worksheet_cells_reader`.

```sh
cargo build --release -p litchi-bench --bin matched_xlsb
bench="${CARGO_TARGET_DIR:-target}/release/matched_xlsb"
"$bench" generate 100000 book.xlsb
"$bench" check book.xlsb
/usr/bin/time -v "$bench" litchi book.xlsb
/usr/bin/time -v "$bench" calamine book.xlsb
```

The `generate` command puts up to 100,000 cells on each worksheet.
Use `generate-single` to measure the same workload on one worksheet,
including its row headers and other structural records.

```sh
"$bench" generate-single 1000000 single.xlsb
"$bench" check single.xlsb
/usr/bin/time -v "$bench" litchi single.xlsb
/usr/bin/time -v "$bench" calamine single.xlsb
```

Use the tracked 18-sheet chart workbook to measure package opening and
relationship processing when there are few cells per sheet.

```sh
small=test-data/microsoft-office/excel/excel-chart-families.xlsb
"$bench" check "$small"
/usr/bin/time -v "$bench" litchi "$small"
/usr/bin/time -v "$bench" calamine "$small"
```

Run the generated workload suite for selected formats.

```sh
LITCHI_BENCH_FORMATS=docx,xlsx LITCHI_BENCH_SIZES=100,1000 \
LITCHI_BENCH_OPS=1000 cargo bench -p litchi --features docx,xlsx \
  --bench unified
```

Measure binary Word and PowerPoint reads on 1,000 and 10,000 generated
paragraphs or text boxes, with 20 text boxes per slide. Each timed iteration
opens a fresh input. The suite measures open alone and open followed by text,
Markdown, metadata, a full query, an unchanged save or conversion. The
`query` workload visits every match. The `query_json` workload also serializes
every matched node's view into a JSON array. DOC targets are DOCX, ODT and
RTF. PPT converts to PPTX. Use the Criterion filter
`large/doc/` or `large/ppt/` to select one format.

```sh
cargo bench -p litchi --features conversion,markdown --bench large_ole
```

Compare packaged and flat OpenDocument reads at 1,000 and 10,000 numeric
cells, text boxes or paragraphs. The generator creates ten cells per row and
twenty text boxes per slide. The suite measures a fresh open alone or followed
by text extraction, Markdown, metadata, a full query or an unchanged save.
The `query_json` case serializes all matched node views into a JSON array.
Additional ODS and FODS inputs end prematurely or contain a misplaced body
after 120,000 cells.

On styled ODT and FODT paragraphs, `filter_align`, `filter_bold` and
`filter_text` visit every match on an already opened document.
`filter_align_bold` combines paragraph and character formatting, while
`filter_bold_italic` checks two character properties. Each filter matches
half the paragraphs. The corresponding `_cold` cases include opening the file.
The `first` case reads the first visible formatting entry of every paragraph.
The `all` case exhausts each paragraph’s public format iterator.
Use a Criterion filter such as `-- large/fodt/filter_align_bold`,
`-- large/odt/all` or
`-- large/ods/truncated` to select a workload.

```sh
cargo bench -p litchi --features ods,odp,odt,markdown --bench large_odf
```

Run the multi-sheet XLSX sweep at 10,000, 100,000 and 1,000,000 numeric cells.
The suite generates compressed packages during setup. It measures open, reading
every cell, cold and warm single edits, edits at different rows, 100 chained
sets, 100 sets in one transaction or atomic batch, save and save followed by
reopen. Single-sheet cases exercise the worksheet event limit and include Excel
view, column and row metadata. The producer cases replace numeric and shared-string
cells on one-column and ten-column worksheets, including direct cell styles and a distinct string for every
text cell. Pass a Criterion filter to select a workload.

```sh
cargo bench -p litchi --features xlsx --bench large_xlsx
```

Run the large-document suite, or append a Criterion filter such as
`-- large/docx/append_100` to select one workload. Each DOCX `query_cold`, `text`, `metadata` and
`markdown` sample reads a newly opened file. Criterion times the read after
setup. The `query` workload reuses its file handle. Enable the `markdown`
feature to time Markdown export.

```sh
cargo bench -p litchi --features docx,xlsx,pptx,markdown --bench large_ooxml
```

The tables and plots below are pinned local runs. The process was pinned to
CPU 0, used generated inputs for the unified suite, and used
`test-data/ooxml/docx/comment.docx` for the matched DOCX comparison. Times are
Criterion time estimates or the probe's elapsed wall time, in milliseconds unless
shown otherwise. Results from different format families are directional because
their packages and semantic models have different sizes.

| Workload | Input | Time |
| --- | --- | ---: |
| Keynote `batch_add` | n=100, 100 ops, one native commit | 21.1 ms |
| Keynote `batch_add` | n=100, 1,000 ops, one native commit | 862 ms |
| Facade DOCX open plus text | 2,344-byte fixture | 52.2 µs |
| Leaf DOCX open plus text | 2,344-byte fixture | 71.2 µs |
| Litchi XLSX open plus cells | 3,053-byte fixture | 131.2 µs |
| Calamine XLSX open plus cells | 3,053-byte fixture | 54.5 µs |

The scaling sweep below used the same generated inputs, CPU pinning, and ten
Criterion samples for every point. The operation count was 100 unless shown
otherwise.

| Workload | Initial n | Operations | Time |
| --- | ---: | ---: | ---: |
| Keynote `batch_set` | 100 | 100 | 47.4 ms |
| Keynote `batch_set` | 100 | 1,000 | 75.7 ms |
| Keynote `batch_set` | 1,000 | 100 | 818.7 ms |
| Keynote `batch_add` | 100 | 100 | 21.1 ms |
| Keynote `batch_add` | 100 | 1,000 | 862 ms |
| Keynote `batch_add` | 1,000 | 100 | refused by the semantic limit |
| DOC `batch_set` | 100 | 100 | 17.5 ms |
| DOC `batch_set` | 1,000 | 100 | 1.09 s |
| ODG `batch_set` | 100 | 100 | 35.9 ms |
| ODG `batch_set` | 1,000 | 100 | 348 ms |
| ODC `batch_set` | 100 | 100 | 0.782 ms |
| ODC `batch_set` | 1,000 | 100 | 6.60 ms |
| ODB `batch_set` | 100 | 100 | 12.4 ms |
| ODB `batch_set` | 1,000 | 100 | 109 ms |
| DOC `batch_add` | 100 | 100 | 78.2 ms |
| DOC `batch_add` | 1,000 | 100 | refused by the semantic limit |
| ODG `batch_add` | 100 | 100 | 203 ms |
| ODG `batch_add` | 1,000 | 100 | 1.35 s |
| ODC `batch_add` | 100 | 100 | 112 ms |
| ODC `batch_add` | 1,000 | 100 | 705 ms |
| ODB `batch_add` | 100 | 100 | 47.3 ms |
| ODB `batch_add` | 1,000 | 100 | 300 ms |

The Keynote batch-add implementation now counts staged drawable ordinals in an
indexed counter and verifies the final slide inventory once per affected slide.
The two measured Keynote batch-add rows use the same initial document size
(`n=100`) and differ in operation count. The initial `n=1000` batch-add case
was refused by the semantic limit and has no timing.
The paired Keynote comparison at `n=100` measured 63.7 ms before the change
and 21.1 ms after it for 100 operations, then 3.19 s before and 862 ms after
it for 1,000 operations. The Keynote `batch_set` rows use the same pinned
Criterion run with 100 operations at `n=100` and `n=1000`, plus 1,000
operations at `n=100`.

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
commit for each set batch.

![Keynote batch-add timings](benchmarks/keynote-batch.svg)

![Matched DOCX facade and leaf timings](benchmarks/matched-docx.svg)

![Matched XLSX Litchi and Calamine timings](benchmarks/matched-xlsx.svg)

![Object-format structural-add timings](benchmarks/object-add.svg)

The benchmark code is intentionally small and uses no corpus captures or
generated binaries. Criterion's normal report output remains under `target/`
and is not part of the repository.


For a paired profile CSV, run `python3 tools/check_profile_pairs.py paired.csv`.
Each file and operation must have matching status and output length, median CPU
within 3%, and peak RSS within 5%. Use the same pinned core and interleave at
least 21 base and candidate measurements for each row under review.
