//! Unified-API benchmarks over every enabled format.
//!
//! Inputs are generated in-process (see `support/mod.rs`), parameterized by
//! document size `n` (elements: paragraphs, shapes, cells, series or
//! queries), so the cost per element and its growth are visible.
//!
//! ```sh
//! cargo bench -p litchi --features all-formats --bench unified
//! # one format, smaller sweep, quick mode:
//! LITCHI_BENCH_FORMATS=docx,xlsx LITCHI_BENCH_SIZES=100,1000 \
//!   cargo bench -p litchi --features docx,xlsx --bench unified -- \
//!   --sample-size 10 --warm-up-time 0.1 --measurement-time 0.1
//! ```
//!
//! Environment:
//! - `LITCHI_BENCH_FORMATS`: comma-separated format names (default: all enabled);
//! - `LITCHI_BENCH_SIZES`: document sizes (default `100,1000,10000`);
//! - `LITCHI_BENCH_OPS`: batch lengths (default `1000,10000`).
//!
//! Groups (`<group>/<format>/<parameter>`):
//! - `detect`: format detection on the bytes alone;
//! - `open`: `open_bytes` (detection plus owner construction);
//! - `text`: `open_bytes` + `File::text` (full plain-text extraction);
//! - `convert/odt_to_docx`: plain and restarted lists in 512 and 4096
//!   endnotes by default, with the `conversion` feature;
//! - `odt_notes`: Markdown on independent notes and DOCX conversion on
//!   body lists interrupted by notes, with the corresponding export features;
//! - `metadata`: `File::metadata` on an opened handle;
//! - `get`: `File::get` of the middle element plus one property read;
//! - `query`: `File::query` over all elements, counting matches;
//! - `set`: one `File::set` on the middle element;
//! - `batch_set`: one atomic `File::batch` of `ops` property sets spread
//!   over the document (`n=<n>,ops=<ops>`);
//! - `batch_add`: one atomic `File::batch` of `ops` structural adds;
//! - `save`: `File::to_bytes` of a handle with one edit;
//! - `roundtrip`: `open_bytes` -> one `set` -> `to_bytes`.

#[cfg(not(litchi_unified))]
fn main() {
    eprintln!("enable at least one format feature, e.g. `--features all-formats`");
}

#[cfg(litchi_unified)]
mod support;

#[cfg(litchi_unified)]
mod bench {
    use std::hint::black_box;
    use std::time::Duration;

    use criterion::{BatchSize, BenchmarkId, Criterion, Throughput};
    use litchi::{BatchMode, Props};

    use crate::support::{self, Spec};

    fn list(name: &str, default: &str) -> Vec<String> {
        std::env::var(name)
            .unwrap_or_else(|_| default.to_owned())
            .split(',')
            .map(|item| item.trim().to_owned())
            .filter(|item| !item.is_empty())
            .collect()
    }

    fn numbers(name: &str, default: &str) -> Vec<usize> {
        list(name, default)
            .iter()
            .map(|item| {
                item.parse()
                    .unwrap_or_else(|_| panic!("{name}: `{item}` is not a number"))
            })
            .collect()
    }

    fn selected() -> Vec<Spec> {
        let names = list("LITCHI_BENCH_FORMATS", "");
        support::specs()
            .into_iter()
            .filter(|spec| names.is_empty() || names.iter().any(|name| name == spec.name))
            .collect()
    }

    fn set_props(spec: &Spec, i: usize, generation: usize) -> Props<'static> {
        Props::from_wire([(spec.set_key, support::value(spec, i, generation))])
    }

    // Include detection, parsing and teardown in the measured operation.
    // Metadata on a retained handle and saving an edited document exercise
    // different code from a cold metadata read and an unmodified save.
    #[cfg(feature = "rtf")]
    fn cold_rtf(c: &mut Criterion) {
        use std::fmt::Write as _;
        let mut source = String::from(r"{\rtf1\ansi{\stylesheet");
        // A cold open validates each style's typed identity and inheritance.
        for id in 0..5 {
            write!(source, r"{{\s{id} Style {id};}}").unwrap();
        }
        source.push_str(r"}{\info{\title Lists}}{\*\listtable");
        for id in 1..=10 {
            write!(source,r"{{\list\listtemplateid{id}{{\listlevel\levelnfc0\levelstartat1{{\leveltext\'02\'00.;}}{{\levelnumbers\'01;}}}}\listid{id}}}").unwrap();
        }
        source.push_str(r"}{\*\listoverridetable");
        for id in 1..=10 {
            write!(
                source,
                r"{{\listoverride\listid{id}\listoverridecount0\ls{id}}}"
            )
            .unwrap();
        }
        source.push_str(r"}\sectd\cols2");
        for i in 0..400 {
            write!(source, r"\pard\plain\s{}\ls{}\ilvl0\li720\fi-360\fs22 Item {i} with {{\b bold}} and {{\i italic}} text.\par ", i % 5, i % 10 + 1).unwrap();
        }
        source.push('}');
        let bytes = source.into_bytes();
        let sample = litchi::open_bytes(bytes.clone()).unwrap();
        assert_eq!(sample.to_bytes().unwrap(), bytes);
        let mut group = c.benchmark_group("cold/rtf");
        group.throughput(Throughput::Bytes(bytes.len() as u64));
        group.bench_function("metadata", |b| {
            b.iter_batched(
                || bytes.clone(),
                |input| {
                    let file = litchi::open_bytes(input).unwrap();
                    black_box(file.metadata().unwrap());
                },
                BatchSize::SmallInput,
            )
        });
        group.bench_function("save", |b| {
            b.iter_batched(
                || bytes.clone(),
                |input| {
                    let file = litchi::open_bytes(input).unwrap();
                    black_box(file.to_bytes().unwrap());
                },
                BatchSize::SmallInput,
            )
        });
        group.finish();
    }

    /// Split hexadecimal digits, including odd runs that divide a byte.
    /// Report throughput in decoded bytes for every layout.
    #[cfg(feature = "rtf")]
    fn rtf_picture_hex(c: &mut Criterion) {
        use std::fmt::Write as _;
        let png = std::fs::read(
            std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
                .join("../../test-data/images/png/lena.png"),
        )
        .unwrap();
        let mut hex = String::with_capacity(png.len() * 2);
        for byte in &png {
            write!(hex, "{byte:02x}").unwrap();
        }
        // Use the same sequence of run lengths on every benchmark run.
        let mut state = 0x9e37_79b9_u32;
        let random: Vec<_> = (0..4096)
            .map(|_| {
                state = state.wrapping_mul(1_664_525).wrapping_add(1_013_904_223);
                1 + (state >> 26) as usize
            })
            .collect();
        let layouts: &[(&str, &[usize], &str)] = &[
            ("continuous", &[hex.len()], ""),
            ("2", &[2], " "),
            ("8", &[8], " "),
            ("16", &[16], " "),
            ("30", &[30], " "),
            ("64", &[64], " "),
            ("128", &[128], " "),
            ("24_8", &[24, 8], " "),
            ("14_18", &[14, 18], " "),
            ("8_2", &[8, 2], " "),
            ("3_5", &[3, 5], " "),
            ("random_1_to_64", &random, " "),
            ("crlf64", &[64], "\r\n"),
            ("crlf128", &[128], "\r\n"),
        ];
        let mut group = c.benchmark_group("cold/rtf/picture_hex");
        group.throughput(Throughput::Bytes(png.len() as u64));
        for &(label, widths, separator) in layouts {
            let mut source = String::from(
                r"{\rtf1\ansi\sectd\cols2\pard Image {\pict\pngblip\picw512\pich512\picwgoal1440\pichgoal960 ",
            );
            let mut rest = hex.as_str();
            for &width in widths.iter().cycle() {
                let (run, tail) = rest.split_at(width.min(rest.len()));
                source.push_str(run);
                if tail.is_empty() {
                    break;
                }
                source.push_str(separator);
                rest = tail;
            }
            source.push_str(r"} End\par}");
            let bytes = source.into_bytes();
            group.bench_function(BenchmarkId::new("open", label), |b| {
                b.iter_batched(
                    || bytes.clone(),
                    |input| black_box(litchi::open_bytes(input).unwrap()),
                    BatchSize::PerIteration,
                );
            });
            let props = Props::from_wire([("columns", "3")]);
            group.bench_function(BenchmarkId::new("section_edit", label), |b| {
                b.iter_batched(
                    || bytes.clone(),
                    |input| {
                        let file = litchi::open_bytes(input).unwrap();
                        let edited = file.set("/section[1]", props.clone()).unwrap();
                        black_box(edited.to_bytes().unwrap())
                    },
                    BatchSize::PerIteration,
                );
            });
        }
        group.finish();
    }

    #[cfg(feature = "conversion")]
    fn convert_notes(c: &mut Criterion) {
        use std::fmt::Write;
        let mut group = c.benchmark_group("convert/odt_to_docx");
        for count in numbers("LITCHI_BENCH_SIZES", "512,4096") {
            group.throughput(Throughput::Elements(count as u64));
            for (name, restart) in [
                ("notes", ""),
                ("restarted_notes", r#"text:start-value="4""#),
            ] {
                let mut xml = String::from(
                    r#"<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.text">
                    <office:styles><text:list-style style:name="L">"#,
                );
                for level in 1..=9 {
                    write!(xml, r#"<text:list-level-style-number text:level="{level}" style:num-format="1" style:num-suffix="."/>"#).unwrap();
                }
                xml.push_str("</text:list-style></office:styles><office:body><office:text>");
                for i in 1..=count {
                    write!(xml, r#"<text:p>Host{i}<text:note text:id="n{i}" text:note-class="endnote"><text:note-citation>{i}</text:note-citation><text:note-body><text:list text:style-name="L"><text:list-header><text:p>Title</text:p></text:list-header><text:list-item><text:p>First</text:p></text:list-item><text:list-item {restart}><text:p>Second</text:p></text:list-item></text:list></text:note-body></text:note></text:p>"#).unwrap();
                }
                xml.push_str("</office:text></office:body></office:document>");
                let bytes = xml.into_bytes();
                group.bench_with_input(BenchmarkId::new(name, count), &bytes, |b, bytes| {
                    b.iter_batched(
                        || bytes.clone(),
                        |bytes| {
                            let file = litchi::open_bytes(bytes).expect("open ODT");
                            black_box(
                                file.convert_to(litchi::FileFormat::Docx)
                                    .expect("convert notes")
                                    .output
                                    .len(),
                            )
                        },
                        BatchSize::LargeInput,
                    );
                });
            }
        }
        group.finish();
    }

    #[cfg(all(feature = "odt", any(feature = "markdown", feature = "conversion")))]
    fn note_workloads(c: &mut Criterion) {
        use std::fmt::Write;
        let mut group = c.benchmark_group("odt_notes");
        for count in numbers("LITCHI_BENCH_SIZES", "1024,4096") {
            group.throughput(Throughput::Elements(count as u64));
            for (name, interrupted) in [
                #[cfg(feature = "markdown")]
                ("independent_markdown", false),
                #[cfg(feature = "conversion")]
                ("interrupted_docx", true),
            ] {
                let mut xml = String::from(
                    r#"<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.text">
                    <office:styles><text:list-style style:name="L"><text:list-level-style-number text:level="1" style:num-format="1" style:num-suffix="."/></text:list-style></office:styles>
                    <office:body><office:text>"#,
                );
                const RESUME: &str =
                    r#"<text:list text:style-name="L" text:continue-numbering="true">"#;
                for i in 0..=count {
                    let in_list = interrupted && i != 0;
                    if in_list {
                        xml.push_str(RESUME);
                        xml.push_str("<text:list-item>");
                    }
                    write!(xml, r#"<text:p>Host{i}<text:note text:id="n{i}" text:note-class="endnote"><text:note-citation>{i}</text:note-citation><text:note-body><text:p>Head{i}</text:p><text:list text:style-name="L"><text:list-item><text:p>First{i}</text:p></text:list-item><text:list-item><text:p>Second{i}</text:p></text:list-item></text:list></text:note-body></text:note></text:p>"#).unwrap();
                    if in_list {
                        write!(xml, "</text:list-item><text:list-item><text:p>Tail{i}</text:p></text:list-item></text:list>").unwrap();
                    }
                }
                xml.push_str(RESUME);
                xml.push_str("<text:list-item><text:p>Last</text:p></text:list-item></text:list></office:text></office:body></office:document>");
                let bytes = xml.into_bytes();
                group.bench_with_input(BenchmarkId::new(name, count), &bytes, |b, bytes| {
                    b.iter_batched(
                        || bytes.clone(),
                        |bytes| {
                            let file = litchi::open_bytes(bytes).expect("open ODT");
                            #[cfg(feature = "conversion")]
                            if interrupted {
                                black_box(
                                    file.convert_to(litchi::FileFormat::Docx)
                                        .expect("convert notes"),
                                );
                            }
                            #[cfg(feature = "markdown")]
                            if !interrupted {
                                use litchi::markdown::ToMarkdown;
                                black_box(file.to_markdown().expect("export notes"));
                            }
                        },
                        BatchSize::LargeInput,
                    );
                });
            }
        }
        group.finish();
    }

    pub(crate) fn run(c: &mut Criterion) {
        let sizes = numbers("LITCHI_BENCH_SIZES", "100,1000,10000");
        let ops = numbers("LITCHI_BENCH_OPS", "1000,10000");
        for spec in selected() {
            let name = spec.name;
            #[cfg(feature = "rtf")]
            if name == "rtf" {
                cold_rtf(c);
                rtf_picture_hex(c);
            }
            #[cfg(all(feature = "odt", any(feature = "markdown", feature = "conversion")))]
            if name == "odt" {
                #[cfg(feature = "conversion")]
                convert_notes(c);
                note_workloads(c);
            }
            let mut group = c.benchmark_group(format!("open/{name}"));
            group.warm_up_time(Duration::from_millis(500));
            for &n in &sizes {
                let bytes = support::document(&spec, n);
                group.throughput(Throughput::Elements(n as u64));
                group.bench_with_input(BenchmarkId::from_parameter(n), &bytes, |b, bytes| {
                    b.iter_batched(
                        || bytes.clone(),
                        |bytes| black_box(litchi::open_bytes(bytes).expect("open")),
                        BatchSize::LargeInput,
                    );
                });
            }
            group.finish();

            let mut group = c.benchmark_group(format!("detect/{name}"));
            let limits = litchi::common::detection::SourceLimits::default();
            for &n in &sizes {
                let bytes = support::document(&spec, n);
                group.bench_with_input(BenchmarkId::from_parameter(n), &bytes, |b, bytes| {
                    b.iter(|| {
                        black_box(
                            litchi::common::detection::detect_file_format_from_bytes(
                                bytes, &limits,
                            )
                            .expect("detect"),
                        )
                    });
                });
            }
            group.finish();

            let mut group = c.benchmark_group(format!("text/{name}"));
            for &n in &sizes {
                let bytes = support::document(&spec, n);
                group.throughput(Throughput::Elements(n as u64));
                group.bench_with_input(BenchmarkId::from_parameter(n), &bytes, |b, bytes| {
                    b.iter_batched(
                        || bytes.clone(),
                        |bytes| {
                            let file = litchi::open_bytes(bytes).expect("open");
                            black_box(file.text().expect("text").len())
                        },
                        BatchSize::LargeInput,
                    );
                });
            }
            group.finish();

            for &n in &sizes {
                let bytes = support::document(&spec, n);
                let file = litchi::open_bytes(bytes.clone()).expect("open");
                let middle = n / 2 + 1;
                let path = (spec.set_path)(middle);

                let mut group = c.benchmark_group(format!("metadata/{name}"));
                group.bench_function(BenchmarkId::from_parameter(n), |b| {
                    b.iter(|| black_box(file.metadata().expect("metadata")));
                });
                group.finish();

                let mut group = c.benchmark_group(format!("get/{name}"));
                group.bench_function(BenchmarkId::from_parameter(n), |b| {
                    b.iter(|| {
                        let node = file.get(path.as_str()).expect("get");
                        let format = node.view().format().expect("view");
                        black_box(format.into_iter().any(|prop| prop.key() == spec.set_key))
                    });
                });
                group.finish();

                let mut group = c.benchmark_group(format!("query/{name}"));
                group.throughput(Throughput::Elements(n as u64));
                group.bench_function(BenchmarkId::from_parameter(n), |b| {
                    b.iter(|| black_box(file.query(spec.selector).expect("query").count()));
                });
                group.finish();

                let mut group = c.benchmark_group(format!("set/{name}"));
                let props = set_props(&spec, middle, 1);
                group.bench_function(BenchmarkId::from_parameter(n), |b| {
                    b.iter(|| black_box(file.set(path.as_str(), props.clone()).expect("set")));
                });
                group.finish();

                let edited = file.set(path.as_str(), props.clone()).expect("set");
                let mut group = c.benchmark_group(format!("save/{name}"));
                group.throughput(Throughput::Bytes(bytes.len() as u64));
                group.bench_function(BenchmarkId::from_parameter(n), |b| {
                    b.iter(|| black_box(edited.to_bytes().expect("save").len()));
                });
                group.finish();

                let mut group = c.benchmark_group(format!("roundtrip/{name}"));
                group.throughput(Throughput::Bytes(bytes.len() as u64));
                group.bench_function(BenchmarkId::from_parameter(n), |b| {
                    b.iter_batched(
                        || bytes.clone(),
                        |bytes| {
                            let file = litchi::open_bytes(bytes).expect("open");
                            let file = file.set(path.as_str(), props.clone()).expect("set");
                            black_box(file.to_bytes().expect("save").len())
                        },
                        BatchSize::LargeInput,
                    );
                });
                group.finish();

                for (label, structural) in [("batch_set", false), ("batch_add", true)] {
                    let mut group = c.benchmark_group(format!("{label}/{name}"));
                    group.sample_size(10);
                    group.warm_up_time(Duration::from_millis(500));
                    for &count in &ops {
                        let items = if structural {
                            support::add_items(&spec, n, count)
                        } else {
                            support::set_items(&spec, n, count, 1)
                        };
                        if let Err(error) = file.batch(&items, BatchMode::Atomic) {
                            eprintln!("skip {label}/{name}/n={n},ops={count}: {error}");
                            continue;
                        }
                        group.throughput(Throughput::Elements(count as u64));
                        group.bench_with_input(
                            BenchmarkId::from_parameter(format!("n={n},ops={count}")),
                            &items,
                            |b, items| {
                                b.iter(|| {
                                    black_box(file.batch(items, BatchMode::Atomic).expect(label))
                                });
                            },
                        );
                    }
                    group.finish();
                }
            }
        }
    }
}

#[cfg(litchi_unified)]
criterion::criterion_group!(benches, bench::run);
#[cfg(litchi_unified)]
criterion::criterion_main!(benches);
