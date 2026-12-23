//! Allocation evidence for values and bounded XLS read projections.
//!
//! The unified-operations performance bar requires value coercion to
//! allocate nothing on the success path (goal, "Allocation discipline").
//! A counting global allocator pins that property for
//! the listed coercion cases (excluding long grouped-number normalization),
//! for the canonical renderings written into a fixed buffer, and for query
//! comparison; it also pins that building a failed parse's error is free, so
//! probing parses in a query costs nothing. XLS adapter tests additionally
//! track requested bytes so a growing vector cannot hide behind one allocation.

use std::alloc::{GlobalAlloc, Layout, System};
use std::cell::Cell;
use std::fmt::{self, Write as _};

use litchi_core::selector::CompareOp;
use litchi_ops::value::{
    Color, ColorContext, Decimal, DotNetDouble, Length, LengthContext, LengthSpec, LengthStyle,
    Rgba, Scalar, Test, Tokens, ValueType, parse_bool, parse_integer, parse_number,
    parse_numeric_text, parse_opacity,
};

// Per-thread counters so other tests in this binary cannot disturb a
// measurement. Const-initialised without destructors, so the allocator can
// read them without allocating or recursing.
thread_local! {
    static ALLOCATIONS: Cell<usize> = const { Cell::new(0) };
    static ALLOCATED_BYTES: Cell<usize> = const { Cell::new(0) };
}

fn record(layout: Layout) {
    let _ = ALLOCATIONS.try_with(|cell| cell.set(cell.get().wrapping_add(1)));
    let _ = ALLOCATED_BYTES.try_with(|cell| cell.set(cell.get().wrapping_add(layout.size())));
}

#[global_allocator]
static ALLOCATOR: CountingAllocator = CountingAllocator;

struct CountingAllocator;

// SAFETY: Every operation delegates to the platform allocator after recording
// counts and requested bytes; the allocator does not alter pointer ownership.
unsafe impl GlobalAlloc for CountingAllocator {
    unsafe fn alloc(&self, layout: Layout) -> *mut u8 {
        record(layout);
        // SAFETY: `layout` is supplied by the standard library allocator API.
        unsafe { System.alloc(layout) }
    }

    unsafe fn alloc_zeroed(&self, layout: Layout) -> *mut u8 {
        record(layout);
        // SAFETY: `layout` is supplied by the standard library allocator API.
        unsafe { System.alloc_zeroed(layout) }
    }

    unsafe fn realloc(&self, pointer: *mut u8, layout: Layout, new_size: usize) -> *mut u8 {
        record(Layout::from_size_align(new_size, layout.align()).unwrap_or(layout));
        // SAFETY: `pointer` and `layout` are exactly the pair returned by a
        // previous allocation delegated to `System`.
        unsafe { System.realloc(pointer, layout, new_size) }
    }

    unsafe fn dealloc(&self, pointer: *mut u8, layout: Layout) {
        // SAFETY: `pointer` and `layout` are exactly the pair returned by a
        // previous allocation delegated to `System`.
        unsafe { System.dealloc(pointer, layout) }
    }
}

fn allocations<T>(body: impl FnOnce() -> T) -> usize {
    allocation_measure(body).0
}

fn allocation_measure<T>(body: impl FnOnce() -> T) -> (usize, usize) {
    let before_count = ALLOCATIONS.with(Cell::get);
    let before_bytes = ALLOCATED_BYTES.with(Cell::get);
    let value = std::hint::black_box(body());
    let after_count = ALLOCATIONS.with(Cell::get);
    let after_bytes = ALLOCATED_BYTES.with(Cell::get);
    drop(value);
    (after_count - before_count, after_bytes - before_bytes)
}

/// A fixed buffer to write canonical text into without a heap.
struct Buffer {
    bytes: [u8; 256],
    len: usize,
}

impl Buffer {
    const fn new() -> Self {
        Self {
            bytes: [0; 256],
            len: 0,
        }
    }
}

impl fmt::Write for Buffer {
    fn write_str(&mut self, text: &str) -> fmt::Result {
        let end = self.len + text.len();
        self.bytes
            .get_mut(self.len..end)
            .ok_or(fmt::Error)?
            .copy_from_slice(text.as_bytes());
        self.len = end;
        Ok(())
    }
}

const LENGTHS: &[(&str, LengthContext)] = &[
    ("914400", LengthContext::Emu),
    ("-914400", LengthContext::Emu),
    ("9.144e5", LengthContext::Emu),
    ("914400emu", LengthContext::Emu),
    ("2.54cm", LengthContext::Emu),
    ("25.4mm", LengthContext::Emu),
    ("1in", LengthContext::Emu),
    ("6pc", LengthContext::Emu),
    ("72pt", LengthContext::Emu),
    ("96px", LengthContext::Emu),
    ("101.6Q", LengthContext::Emu),
    (" 1 IN ", LengthContext::Emu),
    ("2147483647", LengthContext::Extent),
    ("10cm", LengthContext::Extent),
    ("1.5", LengthContext::LineWidth),
    ("2pt", LengthContext::LineWidth),
    ("11", LengthContext::FontSize),
    ("10.5pt", LengthContext::FontSize),
];

const COLORS: &[(&str, ColorContext)] = &[
    ("FF0000", ColorContext::Drawing),
    ("#f00", ColorContext::Drawing),
    ("#F00A", ColorContext::Drawing),
    ("80FF0000", ColorContext::Drawing),
    ("#FF000080", ColorContext::Drawing),
    ("red", ColorContext::Drawing),
    ("CornflowerBlue", ColorContext::Drawing),
    ("transparent", ColorContext::Drawing),
    ("dkBlue", ColorContext::Drawing),
    ("rgb(255, 0, 0)", ColorContext::Drawing),
    ("rgba(255 0 0 / 50%)", ColorContext::Drawing),
    ("hsl(240deg 100% 50%)", ColorContext::Drawing),
    ("hsla(0, 100%, 50%, 0.5)", ColorContext::Drawing),
    ("accent1", ColorContext::Drawing),
    ("accent1+lumMod75+lumOff25", ColorContext::Drawing),
    ("accent1:lumMod75", ColorContext::Drawing),
    ("dk1+lumMod=75500", ColorContext::Drawing),
    ("windowText", ColorContext::Drawing),
    ("accent1+tint40", ColorContext::Spreadsheet),
    ("lt1+tint-25", ColorContext::Spreadsheet),
    ("FFFF0000", ColorContext::Spreadsheet),
    ("auto", ColorContext::Word),
    ("windowText", ColorContext::Word),
    ("1F4E79", ColorContext::Word),
];

static UNDERLINE: Tokens = Tokens::new(
    "underline",
    &["single", "double", "none"],
    &[("dbl", 1), ("sgl", 0)],
);

#[test]
fn the_counter_sees_allocations() {
    assert_eq!(allocations(|| String::from("x")), 1);
    assert_eq!(allocation_measure(|| Vec::<u8>::with_capacity(64)), (1, 64));
    let count = allocations(|| litchi_ops::Error::from(parse_bool("maybe").unwrap_err()));
    assert!(count > 0, "reporting an error allocates its message");
}

#[test]
fn coercions_allocate_nothing_on_success() {
    for &(text, context) in LENGTHS {
        let count = allocations(|| Length::parse_in(text, context).expect("parses"));
        assert_eq!(count, 0, "length {text:?} allocated {count} times");
    }
    for &(text, context) in COLORS {
        let count = allocations(|| Color::parse(text, context).expect("parses"));
        assert_eq!(count, 0, "color {text:?} allocated {count} times");
    }
    let count = allocations(|| {
        (
            parse_bool(" Yes ").expect("parses"),
            parse_number("-1.5e2").expect("parses"),
            parse_integer(" 42 ").expect("parses"),
            parse_numeric_text("(1,234.5)").expect("parses"),
            parse_opacity("30").expect("parses"),
            UNDERLINE.parse(" SGL ").expect("parses"),
            Rgba::named("rebeccapurple").expect("named"),
            Rgba::preset("medAquamarine").expect("preset"),
        )
    });
    assert_eq!(count, 0, "scalars allocated {count} times");
    for ty in [
        ValueType::Bool,
        ValueType::Length(LengthSpec::LINE_WIDTH),
        ValueType::Color(ColorContext::Drawing),
    ] {
        let text = match ty {
            ValueType::Bool => "on",
            ValueType::Length(_) => "0.75",
            _ => "accent2+shade50",
        };
        let count = allocations(|| ty.coerce(text).expect("coerces"));
        assert_eq!(count, 0, "{ty:?} coercion allocated {count} times");
    }
}

#[test]
fn canonical_text_allocates_nothing() {
    let lengths = [0, 1, 1_800, 914_400, 12_192_000, -63, i64::MAX];
    let styles = [
        LengthStyle::Auto,
        LengthStyle::PointsFirst,
        LengthStyle::Lossy,
        LengthStyle::LineWidth,
        LengthStyle::Points,
    ];
    for emu in lengths {
        for style in styles {
            let count = allocations(|| {
                let mut buffer = Buffer::new();
                write!(buffer, "{}", Length::from_emu(emu).display(style)).expect("fits");
                buffer.len
            });
            assert_eq!(count, 0, "{emu} in {style:?} allocated {count} times");
        }
    }
    for &(text, context) in COLORS {
        let color = Color::parse(text, context).expect("parses");
        let count = allocations(|| {
            let mut buffer = Buffer::new();
            write!(buffer, "{color}").expect("fits");
            buffer.len
        });
        assert_eq!(count, 0, "{text:?} printing allocated {count} times");
    }
    let count = allocations(|| {
        let mut buffer = Buffer::new();
        write!(
            buffer,
            "{} {} {} {}",
            DotNetDouble(1e20),
            DotNetDouble(0.000_123),
            Decimal::from_ratio(265, 240, 4).expect("valid"),
            Scalar::Bool(true)
        )
        .expect("fits");
        buffer.len
    });
    assert_eq!(count, 0, "numbers allocated {count} times");
}

#[test]
fn query_comparison_allocates_nothing() {
    let width = Some(ValueType::Length(LengthSpec::EXTENT));
    let fill = Some(ValueType::Color(ColorContext::Drawing));
    let bold = Some(ValueType::Bool);
    let red = Color::rgb(255, 0, 0);
    let cases: &[(CompareOp, &str, Option<ValueType>, Scalar<'_>)] = &[
        (
            CompareOp::Ge,
            "1in",
            width,
            Scalar::Length(Length::from_emu(914_400)),
        ),
        (
            CompareOp::Lt,
            "10cm",
            width,
            Scalar::Length(Length::from_emu(914_400)),
        ),
        (
            CompareOp::Eq,
            "2.54cm",
            width,
            Scalar::Length(Length::from_emu(914_400)),
        ),
        (
            CompareOp::Ne,
            "720000",
            width,
            Scalar::Length(Length::from_emu(914_400)),
        ),
        (CompareOp::Eq, "red", fill, Scalar::Color(red)),
        (CompareOp::Eq, "#FF0000", fill, Scalar::Color(red)),
        (CompareOp::Contains, "ff00", fill, Scalar::Color(red)),
        (CompareOp::Eq, "yes", bold, Scalar::Bool(true)),
        (CompareOp::Gt, "5,000", None, Scalar::Text("12,500")),
        (CompareOp::Eq, "heading1", None, Scalar::Text("Heading1")),
        (
            CompareOp::Contains,
            "ÜBER",
            None,
            Scalar::Text("Überschrift 1"),
        ),
        (CompareOp::Gt, "abc", None, Scalar::Text("abd")),
        (CompareOp::Le, "1e3", None, Scalar::Number(999.5)),
        (CompareOp::Eq, "7", None, Scalar::Int(7)),
    ];
    for &(op, literal, ty, actual) in cases {
        let count = allocations(|| {
            let test = Test::with_text(op, literal, ty);
            (test.eval(Some(actual)), test.eval(None), test.warning())
        });
        assert_eq!(count, 0, "[{op} {literal}] allocated {count} times");
    }
}

#[test]
fn failed_parses_are_free_until_reported() {
    // Building a failed parse's error allocates nothing; its message and
    // suggestion are computed (and may allocate) only when asked for.
    let count = allocations(|| {
        (
            Length::parse_in("12 apples", LengthContext::Emu).is_err(),
            Length::parse_in("2em", LengthContext::Emu).is_err(),
            Length::parse_in("-1", LengthContext::Extent).is_err(),
            Color::parse("reed", ColorContext::Drawing).is_err(),
            Color::parse("accent1+lumMd75", ColorContext::Drawing).is_err(),
            Color::parse("rgb(300, 0, 0)", ColorContext::Word).is_err(),
            parse_bool("maybe").is_err(),
            parse_number("1,000").is_err(),
            UNDERLINE.parse("wavy").is_err(),
        )
    });
    assert_eq!(count, 0, "failed parses allocated {count} times");
}

#[cfg(feature = "xls")]
mod xls_allocations {
    use litchi_core::sheet::{Cell as _, Worksheet as _};
    use litchi_ops::{File, OpenOptions, SourceMode};
    use litchi_xls::writer::Builder;

    use super::allocation_measure;

    fn workbook_bytes(cell_count: usize, sheet_count: usize) -> Vec<u8> {
        assert!(sheet_count > 0, "the fixture needs a first worksheet");
        let mut builder = Builder::new();
        let data = builder.add_worksheet("Data").expect("data worksheet");
        for row in 0..cell_count {
            let row = u32::try_from(row).expect("BIFF row");
            if row == 0 {
                builder
                    .write_string(data, row, 0, "first")
                    .expect("string cell");
            } else {
                builder
                    .write_number(data, row, 0, f64::from(row))
                    .expect("number cell");
            }
        }
        for sheet in 1..sheet_count {
            let name = format!("Sheet{sheet}");
            builder.add_worksheet(&name).expect("catalog worksheet");
        }
        builder
            .build()
            .expect("build XLS fixture")
            .to_bytes()
            .expect("serialize XLS fixture")
    }

    fn eager(bytes: Vec<u8>) -> File {
        litchi_ops::open_bytes_with(bytes, &OpenOptions::new().source_mode(SourceMode::Eager))
            .expect("open eager XLS fixture")
    }

    fn first_cell(file: &File, limited: bool) -> bool {
        let matches = file.query("cell").expect("compile cell query");
        let node = if limited {
            matches
                .limit(1)
                .next()
                .transpose()
                .expect("limited cell query")
        } else {
            matches.first().expect("first cell query")
        };
        let node = node.expect("the fixture has a cell");
        node.kind() == litchi_ops::ElementKind::Cell
    }

    fn assert_first_cell(file: &File) {
        for limited in [false, true] {
            assert!(first_cell(file, limited));
            let matches = file.query("cell").expect("compile cell query");
            let node = if limited {
                matches
                    .limit(1)
                    .next()
                    .transpose()
                    .expect("limited cell query")
            } else {
                matches.first().expect("first cell query")
            }
            .expect("the fixture has a cell");
            assert_eq!(node.path().to_string(), "/sheet[1]/A1");
            assert_eq!(
                node.view().text().expect("cell text").as_deref(),
                Some("first")
            );
        }
    }

    #[test]
    fn eager_cell_query_first_and_limit_do_not_scale_with_cell_count() {
        let small = eager(workbook_bytes(1, 1));
        let large = eager(workbook_bytes(10_000, 1));
        assert_first_cell(&small);
        assert_first_cell(&large);

        for limited in [false, true] {
            let (small_count, small_bytes) = allocation_measure(|| first_cell(&small, limited));
            let (large_count, large_bytes) = allocation_measure(|| first_cell(&large, limited));
            assert!(
                large_count <= small_count + 2,
                "{limited}: first cell used {small_count} allocations in the one-cell workbook and {large_count} in the 10,000-cell workbook"
            );
            assert!(
                large_bytes <= small_bytes + 128,
                "{limited}: first cell used {small_bytes} bytes in the one-cell workbook and {large_bytes} in the 10,000-cell workbook"
            );
        }
    }

    #[test]
    fn eager_ordinal_get_does_not_scale_with_catalog_length() {
        let small = eager(workbook_bytes(1, 1));
        let large = eager(workbook_bytes(1, 100));
        for file in [&small, &large] {
            let node = file.get("/sheet[1]/A1").expect("first cell");
            assert_eq!(node.path().to_string(), "/sheet[1]/A1");
            assert_eq!(
                node.view().text().expect("cell text").as_deref(),
                Some("first")
            );
        }

        let (small_count, small_bytes) = allocation_measure(|| {
            let node = small.get("/sheet[1]/A1").expect("first cell");
            node.kind()
        });
        let (large_count, large_bytes) = allocation_measure(|| {
            let node = large.get("/sheet[1]/A1").expect("first cell");
            node.kind()
        });
        assert!(
            large_count <= small_count + 2,
            "ordinal get used {small_count} allocations in the one-sheet workbook and {large_count} in the 100-sheet workbook"
        );
        assert!(
            large_bytes <= small_bytes + 128,
            "ordinal get used {small_bytes} bytes in the one-sheet workbook and {large_bytes} in the 100-sheet workbook"
        );
    }

    fn native_first_cell(package: &litchi_xls::Package) -> (u32, u32) {
        let workbook = package.workbook();
        let reader = workbook.reader_ref().expect("eager native reader");
        let worksheet = reader.xls_worksheet(0).expect("first native worksheet");
        let mut cells = worksheet.cells();
        let cell = cells
            .next()
            .expect("native cell")
            .expect("native cell read");
        (cell.row(), cell.column())
    }

    #[test]
    fn native_first_cell_iteration_does_not_materialize_the_cell_vector() {
        let small_bytes = workbook_bytes(1, 1);
        let large_bytes = workbook_bytes(10_000, 1);
        let small = litchi_xls::Package::from_bytes(&small_bytes).expect("small native XLS");
        let large = litchi_xls::Package::from_bytes(&large_bytes).expect("large native XLS");
        // The shared Cell projection exposes one-based row and column values.
        assert_eq!(native_first_cell(&small), (1, 1));
        assert_eq!(native_first_cell(&large), (1, 1));

        let (small_count, small_bytes) = allocation_measure(|| native_first_cell(&small));
        let (large_count, large_bytes) = allocation_measure(|| native_first_cell(&large));
        assert!(
            large_count <= small_count + 1,
            "native first cell used {small_count} allocations in the one-cell workbook and {large_count} in the 10,000-cell workbook"
        );
        assert!(
            large_bytes <= small_bytes + 128,
            "native first cell used {small_bytes} bytes in the one-cell workbook and {large_bytes} in the 10,000-cell workbook"
        );
    }
}

#[cfg(feature = "ppt")]
#[test]
fn ppt_selected_reads_add_constant_allocations_over_native_slide_reads() {
    fn deck(slides: usize, shapes: usize) -> (litchi_ops::File, litchi_ppt::Presentation) {
        let mut builder = litchi_ppt::writer::Builder::new();
        for _ in 0..slides {
            let slide = builder.add_slide().expect("slide");
            for _ in 0..shapes {
                builder
                    .add_textbox(slide, 10, 10, 240, 40, "selected text")
                    .expect("textbox");
            }
        }
        let package = builder.build().expect("package");
        let bytes = package.to_bytes().expect("bytes");
        let native = litchi_ppt::Package::from_bytes(&bytes)
            .expect("native")
            .presentation()
            .expect("presentation");
        (litchi_ops::open_bytes(bytes).expect("PPT"), native)
    }
    let (small, small_native) = deck(1, 1);
    let (large, large_native) = deck(100, 1);
    let path = litchi_ops::path::Path::parse("/slide[1]/shape[1]").expect("path");
    let query = litchi_ops::query::Query::parse("shape").expect("query");
    let plan =
        litchi_ops::query::Plan::compile(&query, litchi_core::FileFormat::Ppt).expect("plan");
    let get = |file: &litchi_ops::File| {
        let node = file.get(&path).expect("shape");
        assert_eq!(
            node.view().text().expect("text").as_deref(),
            Some("selected text")
        );
    };
    let first = |file: &litchi_ops::File| {
        let node = file
            .query(&plan)
            .expect("query")
            .first()
            .expect("first")
            .expect("shape");
        assert_eq!(
            node.view().text().expect("text").as_deref(),
            Some("selected text")
        );
    };
    let node = large.get(&path).expect("shared shape");
    let typed = node.as_ppt().expect("PPT node");
    assert_eq!(
        allocation_measure(|| typed.clone()),
        (0, 0),
        "node clones share native data"
    );
    get(&small);
    get(&large);
    first(&small);
    first(&large);
    let small_get = allocation_measure(|| get(&small));
    let large_get = allocation_measure(|| get(&large));
    let small_first = allocation_measure(|| first(&small));
    let large_first = allocation_measure(|| first(&large));
    let native = |presentation: &litchi_ppt::Presentation| {
        let slide = presentation.slide_at(0).expect("slide").expect("first");
        assert_eq!(
            slide.shapes().expect("shapes")[0].text().expect("text"),
            "selected text"
        );
    };
    // Both legs measure warm reads: the presentation's one-slide shape memo
    // serves the facade and native handles alike.
    native(&small_native);
    native(&large_native);
    let small_base = allocation_measure(|| native(&small_native));
    let large_base = allocation_measure(|| native(&large_native));
    let overhead =
        |total: (usize, usize), base: (usize, usize)| (total.0 - base.0, total.1 - base.1);
    assert_eq!(
        overhead(large_get, large_base),
        overhead(small_get, small_base),
        "facade lookup overhead must not scale with unselected slides"
    );
    let (many_shapes, many_shapes_native) = deck(1, 1_000);
    get(&many_shapes);
    native(&many_shapes_native);
    assert_eq!(
        overhead(
            allocation_measure(|| get(&many_shapes)),
            allocation_measure(|| native(&many_shapes_native)),
        ),
        overhead(small_get, small_base),
        "first-shape lookup must not allocate a candidate catalog of siblings"
    );
    assert_eq!(
        overhead(large_first, large_base),
        overhead(small_first, small_base),
        "facade first-match overhead must not scale with unselected slides"
    );
}

#[cfg(feature = "ppt")]
#[test]
fn ppt_coalesced_text_planning_does_not_copy_the_existing_body() {
    fn measure(body: &str) -> (usize, usize) {
        let mut builder = litchi_ppt::writer::Builder::new();
        let slide = builder.add_slide().expect("slide");
        for text in ["warmup", body] {
            builder
                .add_textbox(slide, 10, 10, 240, 40, text)
                .expect("textbox");
        }
        let file =
            litchi_ops::open_bytes(builder.build().expect("package").to_bytes().expect("bytes"))
                .expect("PPT");
        let mut measured = (0, 0);
        let commit = file
            .edit(|edit| {
                edit.set(
                    "/slide[1]/shape[1]",
                    litchi_ops::props! { litchi_ops::Key::wire("text") => "prepared" },
                )?;
                // Opening, decoding the shared scene and publishing are outside
                // this boundary. Only admission into an existing run is measured.
                measured = allocation_measure(|| {
                    edit.set(
                        "/slide[1]/shape[2]",
                        litchi_ops::props! { litchi_ops::Key::wire("text") => "replacement" },
                    )
                    .expect("stage replacement");
                });
                Ok::<_, litchi_ops::Error>(())
            })
            .expect("commit");
        assert_eq!(commit.diagnostics().operations(), 2);
        assert_eq!(
            commit
                .file()
                .get("/slide[1]/shape[2]")
                .expect("shape")
                .view()
                .text()
                .expect("text")
                .as_deref(),
            Some("replacement")
        );
        measured
    }
    let small = measure("old");
    let large = measure(&"old ".repeat(4096));
    assert_eq!(
        large, small,
        "planning must borrow the existing native text body"
    );
}

#[cfg(feature = "doc")]
#[test]
fn a_missing_stylesheet_does_not_multiply_a_shared_doc_property_group() {
    use litchi_cfb::{OleFile, OleWriter};
    use std::io::Cursor;

    const PIECES: u32 = 3000;
    const GROUP_SIZE: u16 = 16000;
    let seed = include_bytes!("../../../test-data/microsoft-office/word/word-text-structure.doc");
    let mut source = OleFile::open(Cursor::new(seed), Default::default()).unwrap();
    let word = source.open_stream(&["WordDocument"]).unwrap();
    let table_name = if word[11] & 2 == 0 {
        "0Table"
    } else {
        "1Table"
    };

    // One group, followed by a PlcPcd whose every Prm1 names group zero.
    let mut clx = vec![1];
    clx.extend(GROUP_SIZE.to_le_bytes());
    clx.resize(3 + usize::from(GROUP_SIZE), 0);
    clx.push(2);
    clx.extend((12 * PIECES + 4).to_le_bytes());
    for cp in 0..=PIECES {
        clx.extend(cp.to_le_bytes());
    }
    for cp in 0..PIECES {
        clx.extend([0, 0]);
        clx.extend((0x4000_0000 + 2 * (2048 + cp)).to_le_bytes());
        clx.extend(1_u16.to_le_bytes());
    }

    let package = |offset: u32| {
        let mut word = word.clone();
        const CLX: usize = 154 + 33 * 8;
        word[154..CLX].fill(0);
        word[CLX..CLX + 4].copy_from_slice(&offset.to_le_bytes());
        word[CLX + 4..CLX + 8].copy_from_slice(&(clx.len() as u32).to_le_bytes());
        let mut writer = OleWriter::new();
        writer.create_stream(&["WordDocument"], &word).unwrap();
        writer.create_stream(&[table_name], &clx).unwrap();
        let mut bytes = Cursor::new(Vec::new());
        writer.write_to(&mut bytes).unwrap();
        bytes.into_inner()
    };
    let valid_text = package(0);
    let (_, allocated) = allocation_measure(|| {
        assert!(matches!(
            litchi_doc::Package::from_bytes(&valid_text),
            Err(litchi_doc::Error::Corrupted(reason)) if reason == "FIB does not contain a stylesheet"
        ));
    });
    // This includes all CFB and DOC parsing, with room for platform differences.
    // A per-piece copy would require 48 MB just for the repeated bytes.
    assert!(allocated < 2 * 1024 * 1024, "requested {allocated} bytes");
    assert!(matches!(
        litchi_doc::Package::from_bytes(&package(u32::MAX)),
        Err(litchi_doc::Error::Corrupted(reason)) if reason.starts_with("CLX offset")
    ));
}

#[cfg(feature = "rtf")]
#[test]
fn rtf_view_materializes_each_body_paragraph_only_once() {
    // Include a high byte so the lexer uses the Latin-1 transport view.
    let count = 2048;
    let mut source = br"{\rtf1\ansi ".to_vec();
    for _ in 0..count {
        source.extend_from_slice(b"caf\xe9\\par ");
    }
    source.push(b'}');
    let file = litchi_ops::open_bytes(source).unwrap();
    let document = file.document().unwrap();
    let (_, bytes) = allocation_measure(|| {
        let elements = document.elements().unwrap();
        assert_eq!(elements.len(), count);
    });
    // Allow one boxed paragraph, its small run vector and the element list.
    // A second collection of full native paragraphs would exceed this.
    let per_paragraph =
        size_of::<litchi_rtf::ParagraphContent<'_>>() + 4 * size_of::<litchi_rtf::Run<'_>>() + 256;
    assert!(bytes <= count * per_paragraph, "requested {bytes} bytes");
}

#[cfg(feature = "ods")]
#[test]
fn late_spreadsheet_structure_errors_do_not_allocate_cell_runs() {
    use std::io::{Cursor, Write};
    use zip::{CompressionMethod, ZipWriter, write::SimpleFileOptions};

    const MIME: &str = "application/vnd.oasis.opendocument.spreadsheet";
    fn package(xml: &[u8]) -> Vec<u8> {
        let mut zip = ZipWriter::new(Cursor::new(Vec::new()));
        let stored = SimpleFileOptions::default().compression_method(CompressionMethod::Stored);
        zip.start_file("mimetype", stored).unwrap();
        zip.write_all(MIME.as_bytes()).unwrap();
        zip.start_file(
            "content.xml",
            stored.compression_method(CompressionMethod::Deflated),
        )
        .unwrap();
        zip.write_all(xml).unwrap();
        zip.start_file("META-INF/manifest.xml", stored).unwrap();
        write!(zip, r#"<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"><manifest:file-entry manifest:full-path="/" manifest:media-type="{MIME}"/><manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/></manifest:manifest>"#).unwrap();
        zip.finish().unwrap().into_inner()
    }

    let cells = "<table:table-cell/>".repeat(10);
    let rows = format!("<table:table-row>{cells}</table:table-row>").repeat(12_000);
    for root in ["document", "document-content"] {
        let flat = root == "document";
        let mime = if flat {
            format!(r#" office:mimetype="{MIME}""#)
        } else {
            String::new()
        };
        let input = |rows: &str, end: &str| {
            let xml = format!(
                r#"<office:{root} xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"{mime}><office:body><office:spreadsheet><table:table table:name="Data">{rows}{end}"#
            );
            if flat {
                xml.into_bytes()
            } else {
                package(xml.as_bytes())
            }
        };
        let close = format!("</office:spreadsheet></office:body></office:{root}>");
        litchi_ops::open_bytes(input("", &format!("</table:table>{close}"))).unwrap();
        for end in [
            String::new(),
            format!("</table:table><office:body/>{close}"),
        ] {
            let expected = litchi_ops::open_bytes(input("", &end)).unwrap_err();
            assert_eq!(expected.code(), litchi_ops::Code::CorruptFile);
            let bytes = input(&rows, &end);
            let (_, requested) = allocation_measure(|| {
                let error = litchi_ops::open_bytes(bytes).unwrap_err();
                assert_eq!(error.code(), expected.code());
                assert_eq!(error.to_string(), expected.to_string());
            });
            // Allow input buffers, inflation and parser scratch. Storing a
            // worksheet would require at least one Cell per physical run.
            assert!(
                requested < 5 * rows.len() + 1_048_576,
                "{root} requested {requested} bytes"
            );
        }
    }
}

#[cfg(feature = "odt")]
#[test]
fn flat_paragraph_json_resolves_each_automatic_style_once() {
    let mut xml = String::from(
        r#"<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" office:mimetype="application/vnd.oasis.opendocument.text"><office:automatic-styles><style:style style:name="P1" style:family="paragraph" style:parent-style-name="Body"><style:paragraph-properties fo:text-align="center"/><style:text-properties fo:font-weight="bold"/></style:style></office:automatic-styles><office:body><office:text>"#,
    );
    // An escaped name requires decoding. Looking it up independently for
    // each character and paragraph key would allocate on every lookup.
    for _ in 0..128 {
        xml.push_str(r#"<text:p text:style-name="P&#49;"><text:span>A</text:span><text:span>B</text:span></text:p><text:p>Plain</text:p>"#);
    }
    xml.push_str("</office:text></office:body></office:document>");
    let file = litchi_ops::open_bytes(xml.into_bytes()).unwrap();
    let mut json = Vec::with_capacity(4096);
    let mut seen = 0;
    for node in file.query("p").unwrap() {
        let node = node.unwrap();
        json.clear();
        let count = allocations(|| serde_json::to_writer(&mut json, &node.view()).unwrap());
        let value: serde_json::Value = serde_json::from_slice(&json).unwrap();
        assert_eq!(
            value["preview"],
            node.view().preview().unwrap().unwrap().to_string()
        );
        if seen % 2 == 0 {
            assert_eq!(value["text"], "AB");
            assert_eq!(value["style"], "Body");
            assert_eq!(value["format"]["align"], "center");
            assert_eq!(value["format"]["bold"], true);
            assert!(
                count < 18,
                "serialized paragraph required {count} allocations"
            );
        } else {
            assert_eq!(value["text"], "Plain");
            assert!(value["format"].get("bold").is_none());
            assert!(value["format"].get("align").is_none());
        }
        seen += 1;
    }
    assert_eq!(seen, 256);
}

#[cfg(all(feature = "odp", feature = "conversion"))]
#[test]
fn repeated_odp_conversion_refusals_do_not_copy_the_archive() {
    use litchi_core::FileFormat;
    use litchi_odf_common::core::{PackageCompression, PackageWriter, StreamingArchiveLimits};
    use std::io::Read;

    let mut writer = PackageWriter::new(StreamingArchiveLimits::default());
    writer
        .set_mimetype("application/vnd.oasis.opendocument.presentation")
        .unwrap();
    writer.add_file("content.xml", br#"<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"><office:body><office:presentation/></office:body></office:document-content>"#).unwrap();
    writer
        .add_file_reader_with_media_type_and_compression(
            "Pictures/data.bin",
            std::io::repeat(0).take(1024 * 1024),
            "application/octet-stream",
            PackageCompression::Stored,
        )
        .unwrap();
    let bytes = writer.finish_to_bytes().unwrap();
    let size = bytes.len();
    let expected =
        litchi_convert::convert(&bytes, FileFormat::Pptx, &litchi_convert::Options::new())
            .unwrap_err()
            .to_string();
    for _ in 0..23 {
        let file = litchi_ops::open_bytes(bytes.clone()).unwrap();
        let (_, requested) = allocation_measure(|| {
            let error = file.convert_to(FileFormat::Pptx).unwrap_err();
            let litchi_ops::error::Source::Conversion(reason) = error.leaf() else {
                panic!("expected the converter's refusal");
            };
            assert_eq!(reason.to_string(), expected);
        });
        assert!(
            requested < size,
            "conversion requested {requested} bytes for a {size}-byte archive"
        );
    }
}

#[cfg(feature = "odt")]
#[test]
fn styled_text_filters_do_not_allocate_per_candidate_or_decode_unrelated_groups() {
    fn document(count: usize, align: &str, weight: &str) -> litchi_ops::File {
        let body = r#"<text:p text:style-name="P">ordinary</text:p><text:h text:style-name="P" text:outline-level="2"><text:span text:style-name="R">title</text:span></text:h>"#.repeat(count);
        let xml = format!(
            r#"<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" office:mimetype="application/vnd.oasis.opendocument.text"><office:automatic-styles><style:style style:name="P" style:family="paragraph" style:parent-style-name="Common"><style:paragraph-properties fo:text-align="{align}" fo:margin-left="2cm"/><style:text-properties fo:font-weight="{weight}" fo:font-style="italic"/></style:style><style:style style:name="R" style:family="text"><style:text-properties fo:font-weight="{weight}" fo:font-style="italic"/></style:style></office:automatic-styles><office:body><office:text>{body}</office:text></office:body></office:document>"#
        );
        litchi_ops::open_bytes(xml.into_bytes()).unwrap()
    }

    fn measure(file: &litchi_ops::File, selector: &str, expected: usize) -> (usize, usize) {
        // Compile outside the counter so plan-cache admission cannot
        // affect the comparison between different document sizes.
        let query = litchi_ops::query::Query::parse(selector).unwrap();
        let plan = litchi_ops::query::Plan::compile(&query, litchi_core::FileFormat::Odt).unwrap();
        let exhaust = || {
            let mut seen = 0;
            for node in file.query(&plan).unwrap() {
                std::hint::black_box(node.unwrap());
                seen += 1;
            }
            assert_eq!(seen, expected, "{selector}");
        };
        exhaust();
        allocation_measure(exhaust)
    }

    let small = document(8, "center", "bold");
    let large = document(512, "center", "bold");
    for selector in [
        "p[align=center]",
        "p[bold=true]",
        "p[text=ordinary]",
        "p[style=Common]",
        "p[align=center][bold=true]",
        "p[bold=true][italic=true]",
        "p[style=Common][align=center]",
        "h[align=center]",
        "h[bold=true]",
        "r[bold=true]",
    ] {
        assert_eq!(
            measure(&small, selector, 8),
            measure(&large, selector, 512),
            "{selector}"
        );
    }
    for selector in ["p", "h", "r[bold=true]"] {
        let node = large.query(selector).unwrap().next().unwrap().unwrap();
        assert_eq!(allocations(|| node.view().format().unwrap()), 0);
        assert_eq!(allocations(|| node.view().format().unwrap().next()), 0);
        // The leaf can allocate while probing alternative length units.
        // Exhaustion should add neither a cache box nor a lexical String.
        let leaf = node.as_odt().unwrap().leaf().unwrap();
        // The view has already resolved this style. Reading local declarations
        // again would include allocations for rebuilding the property slots.
        let style = leaf.automatic_style().unwrap();
        let expected = allocations(|| style.inherited_paragraph_properties().indent());
        assert_eq!(
            allocations(|| node.view().format().unwrap().count()),
            expected,
            "{selector}"
        );
    }
    // Reading an escaped property forces the leaf to decode it into an
    // owned string. An unused group must not do that work.
    for (selector, align, weight) in [
        ("p[align=center]", "center", "b&#111;ld"),
        ("p[bold=true]", "c&#101;nter", "bold"),
        ("p[text=ordinary]", "c&#101;nter", "b&#111;ld"),
    ] {
        let escaped = document(512, align, weight);
        assert_eq!(
            measure(&large, selector, 512),
            measure(&escaped, selector, 512),
            "{selector}"
        );
    }
}

#[cfg(feature = "rtf")]
#[test]
fn rtf_metadata_and_clean_save_do_not_build_an_edit_index() {
    let probe = |count| {
        let mut source = String::from(
            r"{\rtf1\ansi{\stylesheet{\s0 Normal;}{\s1\sbasedon0 Heading;}}{\info{\title Lists}}\sectd\cols2",
        );
        for _ in 0..count {
            source.push_str(r"\pard\s1{\uc2\u945??}{\b Heading}\par ");
        }
        source.push('}');
        let file = litchi_ops::open_bytes(source.as_bytes().to_vec()).unwrap();
        let metadata = allocation_measure(|| file.metadata().unwrap());
        let (allocations, bytes) = allocation_measure(|| file.to_bytes().unwrap());
        assert_eq!(file.to_bytes().unwrap(), source.as_bytes());
        (metadata, allocations, bytes - source.len())
    };
    assert_eq!(probe(1), probe(1024));
}
