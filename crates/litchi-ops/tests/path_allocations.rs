//! Allocation evidence for path resolution.
//!
//! The performance bar requires that resolving a short path allocates nothing
//! on the success path: names fold into a stack buffer, the alias and rule
//! tables are `static`, the classified step borrows from the parsed path, and
//! "did you mean" suggestions run only on the error path. This test pins that
//! with a counting allocator, as `litchi-core`'s `selector_allocations` test
//! does for parsing, over the crate's test-only fake formats. A `find` miss
//! allocates nothing either: it computes no suggestion.

use std::alloc::{GlobalAlloc, Layout, System};
use std::cell::Cell;

use litchi_ops::Code;
use litchi_ops::path::__fake::{Document, find, get};
use litchi_ops::path::{IntoPath, Path};

// Per-thread counters so other tests in this binary cannot disturb a
// measurement. Const-initialised without destructors, so the allocator can
// read them without allocating or recursing.
thread_local! {
    static ALLOCATIONS: Cell<usize> = const { Cell::new(0) };
    static ALLOCATED_BYTES: Cell<usize> = const { Cell::new(0) };
}

fn record(size: usize) {
    let _ = ALLOCATED_BYTES.try_with(|cell| cell.set(cell.get().wrapping_add(size)));
    let _ = ALLOCATIONS.try_with(|cell| cell.set(cell.get().wrapping_add(1)));
}

#[global_allocator]
static ALLOCATOR: CountingAllocator = CountingAllocator;

struct CountingAllocator;

// SAFETY: Every operation delegates to the platform allocator after recording
// only counts; the allocator does not alter pointer ownership.
unsafe impl GlobalAlloc for CountingAllocator {
    unsafe fn alloc(&self, layout: Layout) -> *mut u8 {
        record(layout.size());
        // SAFETY: `layout` is supplied by the standard library allocator API.
        unsafe { System.alloc(layout) }
    }

    unsafe fn alloc_zeroed(&self, layout: Layout) -> *mut u8 {
        record(layout.size());
        // SAFETY: `layout` is supplied by the standard library allocator API.
        unsafe { System.alloc_zeroed(layout) }
    }

    unsafe fn realloc(&self, pointer: *mut u8, layout: Layout, new_size: usize) -> *mut u8 {
        record(new_size);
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
    let before = ALLOCATIONS.with(Cell::get);
    let value = std::hint::black_box(body());
    let after = ALLOCATIONS.with(Cell::get);
    drop(value);
    after - before
}

/// Typical three- to six-step paths, each with at most one predicate per
/// step, so parsing the text allocates nothing either.
const TEXT_PATHS: &[(Document, &str, &str)] = &[
    (Document::Word, "/body/p[2]/r[1]", "r"),
    (Document::Word, "/body/tbl[1]/tr[2]/tc[1]/p[1]/r[2]", "r"),
    (
        Document::Word,
        "/BODY/Paragraph[@paraId=1a2b3c4d]/hyperlink[1]",
        "hyperlink",
    ),
    (Document::Word, "/body/table[1]/row[1]/cell[2]/p[1]", "p"),
    (Document::Word, "/body/sdt[@sdtId=7]/p[1]/r[1]", "r"),
    (Document::Word, "/body/p[last()]/r[1]", "r"),
    (Document::Word, "/header[@type=first]/p[1]", "p"),
    (Document::Word, "/footnotes/footnote[2]/p[1]/r[1]", "r"),
    (Document::Word, "/footnote[2]/p[1]/r[1]", "r"),
    (Document::Word, "/comments/comment[@commentId=1]/p[1]", "p"),
    (Document::Word, "/styles/Heading1/tab[1]", "tab"),
    (
        Document::Word,
        "/numbering/abstractNum[@id=1]/level[1]",
        "level",
    ),
    (
        Document::Presentation,
        "/slide[1]/shape[@name=Title 1]",
        "shape",
    ),
    (
        Document::Presentation,
        "/slide[2]/shape[@name=ÄRGER]",
        "shape",
    ),
    (
        Document::Presentation,
        "/slide[1]/table[@name=grid]/tr[1]/tc[2]",
        "tc",
    ),
    (
        Document::Presentation,
        "/slideMaster[1]/layout[1]/shape[1]",
        "shape",
    ),
    (
        Document::Presentation,
        "/slide[1]/ph[ctrTitle]",
        "placeholder",
    ),
    (Document::Workbook, "/Sheet1/A1", "cell"),
    (Document::Workbook, "Sheet1!B2", "cell"),
    (Document::Workbook, "'Data Q1'!A1:C5", "range"),
    (Document::Workbook, "Sheet1!3:3", "row"),
    (Document::Workbook, "Sheet1!B:B", "col"),
    (Document::Workbook, "/sheet[2]/row[2]", "row"),
    (Document::Workbook, "/Chart/B2", "cell"),
    (Document::Workbook, "/STRAßE/B2", "cell"),
    (Document::Workbook, "/namedrange[Total]", "namedrange"),
    (Document::Workbook, "/Sheet1/table[@name=sales]", "table"),
];

/// Paths whose text parse allocates (two stacked brackets keep their
/// predicates in a `Vec`), resolved here from a parsed `Path`.
const STACKED: &[(Document, &str, &str)] = &[
    (
        Document::Presentation,
        "/slide[1]/placeholder[@type=body][@idx=1]",
        "placeholder",
    ),
    (
        Document::Word,
        "/body/p[@paraId=1A2B3C4D][@textId=77AA0001]/r[2]",
        "r",
    ),
];

#[test]
fn text_paths_parse_and_resolve_without_allocating() {
    for &(document, text, kind) in TEXT_PATHS {
        assert_eq!(
            get(document, litchi_ops::path::raw::path(text).unwrap()).expect(text),
            kind,
            "{text}"
        );
        let count =
            allocations(|| get(document, litchi_ops::path::raw::path(text).unwrap()).expect(text));
        assert_eq!(count, 0, "{text:?} allocated {count} times");
        let count =
            allocations(|| find(document, litchi_ops::path::raw::path(text).unwrap()).expect(text));
        assert_eq!(count, 0, "find {text:?} allocated {count} times");
    }
}

#[test]
fn parsed_paths_resolve_without_allocating() {
    for &(document, text, kind) in TEXT_PATHS.iter().chain(STACKED) {
        let parsed = text.into_path().expect(text);
        let path: &Path<'_> = parsed.path();
        assert_eq!(
            get(document, litchi_ops::path::raw::path(path).unwrap()).expect(text),
            kind,
            "{text}"
        );
        let count =
            allocations(|| get(document, litchi_ops::path::raw::path(path).unwrap()).expect(text));
        assert_eq!(count, 0, "{text:?} allocated {count} times");
    }
}

#[test]
fn find_misses_compute_no_suggestion() {
    let misses: &[(Document, &str)] = &[
        (Document::Word, "/body/p[99]/r[1]"),
        (Document::Word, "/body/p[@paraId=DEADBEEF]"),
        (Document::Word, "/styles/Missing"),
        (Document::Workbook, "/Sheet9/A1"),
        (Document::Workbook, "/namedrange[Nope]"),
        (Document::Presentation, "/slide[1]/shape[@name=Nope]"),
    ];
    for &(document, text) in misses {
        assert_eq!(
            find(document, litchi_ops::path::raw::path(text).unwrap()).expect(text),
            None,
            "{text}"
        );
        let count =
            allocations(|| find(document, litchi_ops::path::raw::path(text).unwrap()).expect(text));
        assert_eq!(count, 0, "find {text:?} allocated {count} times");
        // `get` builds the error, message and suggestion on the error path.
        let error = get(document, litchi_ops::path::raw::path(text).unwrap()).unwrap_err();
        assert_eq!(error.code(), Code::PathNotFound, "{text}");
        assert!(error.suggestion().is_some(), "{text}");
        assert!(
            allocations(|| get(document, litchi_ops::path::raw::path(text).unwrap()).unwrap_err())
                > 0,
            "{text}"
        );
    }
}

#[test]
fn lowercase_column_letters_remain_borrowed() {
    let count = allocations(|| get(Document::Workbook, "Sheet1!b:b").expect("column"));
    assert_eq!(count, 0);
}

#[path = "support/query_allocations.rs"]
mod query_allocations;

#[cfg(feature = "docx")]
#[test]
fn capability_construction_and_iteration_allocate_nothing() {
    assert_eq!(
        allocations(|| {
            let caps = litchi_ops::capabilities::Capabilities::of(litchi_core::FileFormat::Docx);
            for element in caps.elements() {
                std::hint::black_box(element.operations());
                for path in element.paths() {
                    std::hint::black_box(path);
                }
                for property in element.properties() {
                    std::hint::black_box(property.value_type());
                }
            }
            std::hint::black_box(caps.gaps().count());
        }),
        0
    );
}

#[cfg(feature = "docx")]
#[test]
fn docx_effective_filters_reuse_ancestor_blocks() {
    use litchi_core::FileFormat;
    use litchi_ops::raw::Action;
    fn control(s: &str) -> String {
        format!("<w:sdt><w:sdtContent>{s}</w:sdtContent></w:sdt>")
    }
    fn cell(s: &str) -> String {
        format!("<w:tbl><w:tr><w:tc>{s}<w:p/></w:tc></w:tr></w:tbl>")
    }
    let p = "<w:p><w:r><w:rPr><w:rtl/></w:rPr><w:t>T</w:t></w:r></w:p>";
    for case in 0..6 {
        let work = [32, 256].map(|n| {
            let body = match case {
                0 => control(&p.repeat(n)),
                1 => control(&cell(p).repeat(n)),
                2 => cell(&control(&p.repeat(n))),
                3 => cell(&control(p).repeat(n)),
                4 => cell(&cell(p).repeat(n)),
                _ => cell(&control(&cell(&control(&cell(p).repeat(n))))),
            };
            let file = litchi_ops::create(FileFormat::Docx)
                .unwrap()
                .raw_set("/document", "//w:body", Action::Prepend, Some(&body))
                .unwrap()
                .file;
            // Rebuilding a block index copies all sibling ranges. Count their
            // allocation volume, including reallocations, across the walk.
            let before = ALLOCATED_BYTES.with(Cell::get);
            allocations(|| {
                let matches = file
                    .query("r[effective.rtl=true]")
                    .unwrap()
                    .inspect(|v| assert!(v.is_ok()))
                    .count();
                assert_eq!(matches, n);
            });
            ALLOCATED_BYTES.with(Cell::get) - before
        });
        assert!(
            work[1] <= 10 * work[0],
            "case {case}, allocated bytes {work:?}"
        );
    }
}

#[cfg(feature = "docx")]
#[test]
fn docx_revision_paths_do_not_allocate_per_unmarked_paragraph() {
    let count = |paragraphs, marker: &str| {
        let xml = format!(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>{}{marker}</w:body></w:document>"#,
            "<w:p><w:r><w:t>text</w:t></w:r></w:p>".repeat(paragraphs)
        );
        let reader = litchi_docx::revision::Reader::new(Default::default());
        allocations(|| reader.main_xml(xml.as_bytes()).unwrap())
    };
    for marker in ["", r#"<w:p><w:ins w:id="0" w:author="Ada"/></w:p>"#] {
        let small = count(16, marker);
        let large = count(2048, marker);
        assert!(large <= small + 8, "{small} allocations grew to {large}");
    }
}

#[cfg(feature = "docx")]
#[test]
fn revision_reader_resolves_fragment_prefixes_once_per_element() {
    // Standalone paragraph fragments may inherit their Word prefix. The
    // namespace reader allocates the unresolved prefix on each lookup.
    let count = |child: &str| {
        let xml = format!("<w:p>{}</w:p>", child.repeat(1024));
        let reader = litchi_docx::revision::Reader::new(Default::default());
        allocations(|| reader.main_xml(xml.as_bytes()).unwrap())
    };
    let empty = count("<w:r/>");
    let paired = count("<w:r></w:r>");
    assert!(
        paired <= empty + 4,
        "{paired} allocations for paired tags versus {empty} for empty tags"
    );
}

#[cfg(feature = "docx")]
#[test]
fn locating_a_wrapped_cell_does_not_allocate_for_later_rows() {
    use litchi_core::Position;
    use litchi_docx::document::{ElementPath, ElementStep, raw};
    let first = Position::new(0);
    let path = ElementPath::new([
        ElementStep::Table(first),
        ElementStep::Row(first),
        ElementStep::Cell(first),
        ElementStep::Paragraph(first),
    ]);
    let count = |rows| {
        let row = "<w:customXml><w:tr><w:sdt><w:sdtContent><w:tc><w:p/></w:tc></w:sdtContent></w:sdt></w:tr></w:customXml>";
        let xml = format!(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:tbl>{}</w:tbl></w:body></w:document>"#,
            row.repeat(rows)
        );
        let tree = raw::Tree::from_xml(xml.into_bytes(), raw::Limits::default()).unwrap();
        allocations(|| tree.projected().element_range(&path).unwrap())
    };
    let small = count(2);
    let large = count(1000);
    assert!(large <= small + 4, "{small} allocations grew to {large}");
}
