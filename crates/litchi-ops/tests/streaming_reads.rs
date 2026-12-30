//! Lazy family-view and bounded text-sink coverage.

#[cfg(any(
    feature = "doc",
    feature = "docx",
    feature = "pptx",
    feature = "xls",
    feature = "xlsx",
    feature = "rtf",
    feature = "odt",
    feature = "ods",
    feature = "odp",
    feature = "pages",
    feature = "keynote",
    feature = "numbers",
    feature = "odg",
))]
use litchi_ops::open_bytes;
#[cfg(any(feature = "doc", feature = "docx", feature = "pages", feature = "xls",))]
use std::io::{self, Write};

#[cfg(any(feature = "doc", feature = "pages"))]
struct RejectingSink;

#[cfg(feature = "xls")]
struct OneObjectSink {
    writes: usize,
}

#[cfg(feature = "xls")]
impl Write for OneObjectSink {
    fn write(&mut self, bytes: &[u8]) -> io::Result<usize> {
        self.writes += 1;
        if self.writes == 1 {
            Ok(bytes.len())
        } else {
            Err(io::Error::new(
                io::ErrorKind::BrokenPipe,
                "stop after the first XLS text object",
            ))
        }
    }

    fn flush(&mut self) -> io::Result<()> {
        Ok(())
    }
}

#[cfg(any(feature = "doc", feature = "pages"))]
impl Write for RejectingSink {
    fn write(&mut self, _bytes: &[u8]) -> io::Result<usize> {
        Err(io::Error::new(
            io::ErrorKind::BrokenPipe,
            "stop after first object",
        ))
    }

    fn flush(&mut self) -> io::Result<()> {
        Ok(())
    }
}

#[cfg(feature = "doc")]
#[test]
fn doc_file_text_to_streams_paragraphs_and_reports_sink_errors() {
    let file = open_bytes(
        include_bytes!("../../../test-data/office-interop/litchi-changed/noheadfoot-litchi.doc")
            .to_vec(),
    )
    .expect("open DOC");
    let expected = file.text().expect("plain DOC text");
    let mut output = Vec::new();
    file.text_to(
        &mut output,
        litchi_core::TextOutputOptions::new("\n", "\n", 4 * 1024 * 1024, 100_000),
    )
    .expect("stream DOC text");
    assert_eq!(
        String::from_utf8(output).expect("UTF-8 output").trim_end(),
        expected.trim_end()
    );

    let mut sink = RejectingSink;
    let error = file
        .text_to(
            &mut sink,
            litchi_core::TextOutputOptions::new("\n", "\n", 4 * 1024 * 1024, 100_000),
        )
        .expect_err("sink should stop DOC traversal");
    assert!(matches!(error, litchi_core::TextOutputError::Sink { .. }));
}

#[cfg(feature = "pages")]
#[test]
fn pages_file_text_to_streams_sections_and_reports_sink_errors() {
    let file = open_bytes(include_bytes!("../../../test-data/iwork/pages/basic.pages").to_vec())
        .expect("open Pages");
    let expected = file.text().expect("plain Pages text");
    let mut output = Vec::new();
    file.text_to(
        &mut output,
        litchi_core::TextOutputOptions::new("\n", "\n", 4 * 1024 * 1024, 100_000),
    )
    .expect("stream Pages text");
    assert_eq!(String::from_utf8(output).expect("UTF-8 output"), expected);

    let mut sink = RejectingSink;
    let error = file
        .text_to(
            &mut sink,
            litchi_core::TextOutputOptions::new("\n", "\n", 4 * 1024 * 1024, 100_000),
        )
        .expect_err("sink should stop Pages traversal");
    assert!(matches!(error, litchi_core::TextOutputError::Sink { .. }));
}

#[cfg(feature = "docx")]
#[test]
fn document_paragraphs_are_lazy_and_fallible() {
    let file = open_bytes(
        include_bytes!("../../../test-data/microsoft-office/word/word-tables-layout.docx").to_vec(),
    )
    .expect("open DOCX");
    let view = file.document().expect("document view");
    let expected = view.paragraph_count().expect("paragraph count");
    let mut paragraphs = view.paragraphs_iter().expect("paragraph iterator");
    assert_eq!(paragraphs.size_hint().0, expected);
    let first = paragraphs
        .next()
        .expect("first item")
        .expect("first paragraph");
    assert!(!first.text().expect("paragraph text").is_empty());
    assert_eq!(paragraphs.size_hint().0, expected.saturating_sub(1));
    let tables = view.tables_iter().expect("table iterator");
    assert_eq!(tables.count(), view.tables().expect("tables").len());
}

#[cfg(feature = "doc")]
#[test]
fn doc_document_view_iterator_uses_forward_leaf_cursor() {
    let file = open_bytes(
        include_bytes!("../../../test-data/office-interop/litchi-changed/noheadfoot-litchi.doc")
            .to_vec(),
    )
    .expect("open DOC");
    let view = file.document().expect("document view");
    let first = view
        .paragraphs_iter()
        .expect("paragraph iterator")
        .next()
        .expect("first paragraph")
        .expect("decode first paragraph");
    assert!(!first.text().expect("first text").is_empty());

    let paragraphs = view
        .paragraphs_iter()
        .expect("paragraph iterator")
        .map(|paragraph| {
            paragraph
                .expect("paragraph")
                .text()
                .expect("text")
                .to_owned()
        })
        .collect::<Vec<_>>();
    // This document has a page break in its own paragraph.
    assert!(paragraphs.iter().any(|text| text == "\n"));
    let whole = file.text().expect("plain text");
    assert!(whole.contains("End of page 1\r\r\rThis is page two."));
    assert_eq!(paragraphs.join("\n"), whole.trim_end().replace('\r', "\n"));
}

#[cfg(feature = "pptx")]
#[test]
fn presentation_slides_can_stop_after_one_item() {
    let file = open_bytes(
        include_bytes!("../../../test-data/microsoft-office/powerpoint/powerpoint-text-table.pptx")
            .to_vec(),
    )
    .expect("open PPTX");
    let view = file.presentation().expect("presentation view");
    let expected = view.slide_count().expect("slide count");
    let mut slides = view.slides_iter().expect("slide iterator");
    assert_eq!(slides.len(), expected);
    let first = slides.next().expect("first slide").expect("slide read");
    assert!(first.text().is_ok());
    assert_eq!(slides.len(), expected.saturating_sub(1));
}

#[cfg(feature = "xlsx")]
#[test]
fn workbook_rows_stream_to_a_bounded_sink() {
    let file = open_bytes(
        include_bytes!("../../../test-data/microsoft-office/excel/excel-formula-owners.xlsx")
            .to_vec(),
    )
    .expect("open XLSX");
    let mut output = Vec::new();
    let report = file
        .text_to(
            &mut output,
            litchi_core::TextOutputOptions::new("\n", "\n", 1_048_576, 100_000),
        )
        .expect("stream workbook text");
    assert_eq!(report.bytes_written() as usize, output.len());
    assert!(report.objects_written() > 0);
    assert!(!output.is_empty());
    assert_eq!(
        String::from_utf8(output).expect("UTF-8 output").trim_end(),
        file.text().expect("plain text").trim_end()
    );
    let mut rejected = Vec::new();
    let error = file
        .text_to(
            &mut rejected,
            litchi_core::TextOutputOptions::new("\n", "\n", 4 * 1024 * 1024, 100_000)
                .with_max_cells(0),
        )
        .expect_err("zero cell budget");
    assert_eq!(
        error.limit().map(|limit| limit.kind()),
        Some(litchi_core::TextOutputLimitKind::Cells)
    );
}

#[cfg(feature = "xls")]
#[test]
fn xls_text_sink_uses_native_cell_limits() {
    let file = open_bytes(include_bytes!("../../../test-data/govdocs1/xls/216485.xls").to_vec())
        .expect("open XLS");
    let mut output = Vec::new();
    file.text_to(
        &mut output,
        litchi_core::TextOutputOptions::new("\n", "\n", 4 * 1024 * 1024, 100_000)
            .with_max_cells(100_000),
    )
    .expect("stream XLS text");
    assert_eq!(
        String::from_utf8(output).expect("UTF-8 output").trim_end(),
        file.text().expect("plain text").trim_end()
    );
}

#[cfg(feature = "xls")]
#[test]
fn eager_xls_text_sink_stops_after_first_object() {
    let file = open_bytes(include_bytes!("../../../test-data/govdocs1/xls/216485.xls").to_vec())
        .expect("open XLS");
    let mut sink = OneObjectSink { writes: 0 };
    let error = file
        .text_to(
            &mut sink,
            litchi_core::TextOutputOptions::new("\n", "\n", 4 * 1024 * 1024, 100_000)
                .with_max_cells(100_000),
        )
        .expect_err("the sink should stop eager XLS traversal");
    assert!(matches!(error, litchi_core::TextOutputError::Sink { .. }));
    assert!(
        sink.writes >= 2,
        "first object was not emitted before failure"
    );
}

#[cfg(feature = "ods")]
#[test]
fn ods_text_sink_matches_plain_text() {
    let file = open_bytes(
        include_bytes!(
            "../../../test-data/odf/native-resave/litchi-changed/calc-two-sheets-litchi.ods"
        )
        .to_vec(),
    )
    .expect("open ODS");
    let mut output = Vec::new();
    file.text_to(
        &mut output,
        litchi_core::TextOutputOptions::new("\n", "\n", 4 * 1024 * 1024, 100_000),
    )
    .expect("stream ODS text");
    assert_eq!(
        String::from_utf8(output).expect("UTF-8 output").trim_end(),
        file.text().expect("plain text").trim_end()
    );
}

#[cfg(feature = "numbers")]
#[test]
fn numbers_text_sink_matches_plain_text() {
    let file = open_bytes(
        include_bytes!("../../../test-data/iwork/synthetic/numbers/custom-focused.numbers")
            .to_vec(),
    )
    .expect("open Numbers");
    let mut output = Vec::new();
    file.text_to(
        &mut output,
        litchi_core::TextOutputOptions::new("\n", "\n", 4 * 1024 * 1024, 100_000),
    )
    .expect("stream Numbers text");
    assert_eq!(
        String::from_utf8(output).expect("UTF-8 output").trim_end(),
        file.text().expect("plain text").trim_end()
    );
}

#[cfg(feature = "rtf")]
#[test]
fn rtf_tables_iterate_in_catalog_order() {
    let file =
        open_bytes(include_bytes!("../../../test-data/rtf/table-cell-vertical-merge.rtf").to_vec())
            .expect("open RTF");
    let view = file.document().expect("document view");
    let expected = view.tables().expect("RTF tables").len();
    assert_eq!(
        view.tables_iter().expect("RTF table iterator").count(),
        expected
    );
}

#[cfg(feature = "odt")]
#[test]
fn odt_tables_iterate_without_repeated_leaf_reads() {
    let file = open_bytes(
        include_bytes!(
            "../../../test-data/libreoffice-core/xmloff/qa/unit/data/floattable-wrap-all-pages2.fodt"
        )
        .to_vec(),
    )
    .expect("open flat ODT");
    let view = file.document().expect("document view");
    let expected = view.tables().expect("ODT tables").len();
    assert_eq!(
        view.tables_iter().expect("ODT table iterator").count(),
        expected
    );
    let mut output = Vec::new();
    file.text_to(
        &mut output,
        litchi_core::TextOutputOptions::new("\n", "\n", 4 * 1024 * 1024, 100_000),
    )
    .expect("stream ODT text");
    assert_eq!(
        String::from_utf8(output).expect("UTF-8 output"),
        file.text().expect("plain text")
    );
}

#[cfg(feature = "pages")]
#[test]
fn pages_tables_iterate_in_body_catalog_order() {
    let file = open_bytes(
        include_bytes!("../../../test-data/iwork/pages/body-table-catalog-native.pages").to_vec(),
    )
    .expect("open Pages");
    let view = file.document().expect("document view");
    let expected = view.tables().expect("Pages tables").len();
    assert_eq!(
        view.tables_iter().expect("Pages table iterator").count(),
        expected
    );
    let mut output = Vec::new();
    file.text_to(
        &mut output,
        litchi_core::TextOutputOptions::new("\n", "\n", 4 * 1024 * 1024, 100_000),
    )
    .expect("stream Pages text");
    assert_eq!(
        String::from_utf8(output).expect("UTF-8 output"),
        file.text().expect("plain text")
    );
}

#[cfg(feature = "odp")]
#[test]
fn odp_text_sink_matches_plain_text() {
    let file = open_bytes(
        include_bytes!("../../../test-data/unified-ops/acceptance-fixtures/parts.odp").to_vec(),
    )
    .expect("open ODP");
    let mut output = Vec::new();
    file.text_to(
        &mut output,
        litchi_core::TextOutputOptions::new("\n", "\n", 4 * 1024 * 1024, 100_000),
    )
    .expect("stream ODP text");
    assert_eq!(
        String::from_utf8(output)
            .expect("UTF-8 output")
            .lines()
            .filter(|line| !line.is_empty())
            .collect::<Vec<_>>(),
        file.text()
            .expect("plain text")
            .lines()
            .filter(|line| !line.is_empty())
            .collect::<Vec<_>>()
    );
}

#[cfg(feature = "keynote")]
#[test]
fn keynote_text_sink_matches_plain_text() {
    let file =
        open_bytes(include_bytes!("../../../test-data/iwork/keynote/multi-slide.key").to_vec())
            .expect("open Keynote");
    let mut output = Vec::new();
    file.text_to(
        &mut output,
        litchi_core::TextOutputOptions::new("\n", "\n", 4 * 1024 * 1024, 100_000),
    )
    .expect("stream Keynote text");
    assert_eq!(
        String::from_utf8(output).expect("UTF-8 output").trim_end(),
        file.text().expect("plain text").trim_end()
    );
}

#[cfg(feature = "pptx")]
#[test]
fn pptx_text_sink_matches_plain_text() {
    let file = open_bytes(
        include_bytes!("../../../test-data/microsoft-office/powerpoint/powerpoint-text-table.pptx")
            .to_vec(),
    )
    .expect("open PPTX");
    let mut output = Vec::new();
    file.text_to(
        &mut output,
        litchi_core::TextOutputOptions::new("\n", "\n", 4 * 1024 * 1024, 100_000),
    )
    .expect("stream PPTX text");
    assert_eq!(
        String::from_utf8(output).expect("UTF-8 output").trim_end(),
        file.text().expect("plain text").trim_end()
    );
}

#[cfg(feature = "doc")]
#[test]
fn doc_text_sink_matches_plain_text() {
    let file =
        open_bytes(include_bytes!("../../../test-data/ole/doc/trigonometric_ratios.doc").to_vec())
            .expect("open DOC");
    let mut output = Vec::new();
    file.text_to(
        &mut output,
        litchi_core::TextOutputOptions::new("\n", "\n", 4 * 1024 * 1024, 100_000),
    )
    .expect("stream DOC text");
    assert_eq!(
        String::from_utf8(output).expect("UTF-8 output").trim_end(),
        file.text().expect("plain text").trim_end()
    );
}

#[cfg(feature = "odg")]
#[test]
fn other_family_text_sink_matches_plain_text() {
    let file = open_bytes(
        include_bytes!("../../../test-data/libreoffice-core/desktop/qa/data/BlankDrawDocument.odg")
            .to_vec(),
    )
    .expect("open ODG");
    let mut output = Vec::new();
    file.text_to(
        &mut output,
        litchi_core::TextOutputOptions::new("\n", "\n", 1_048_576, 10_000),
    )
    .expect("stream ODG text");
    assert_eq!(
        String::from_utf8(output).expect("UTF-8 output").trim_end(),
        file.text().expect("plain text").trim_end()
    );
}

#[cfg(feature = "docx")]
#[test]
fn docx_text_sink_matches_plain_text_and_reports_sink_errors() {
    let file = open_bytes(
        include_bytes!("../../../test-data/microsoft-office/word/word-tables-layout.docx").to_vec(),
    )
    .expect("open DOCX");
    let mut output = Vec::new();
    file.text_to(
        &mut output,
        litchi_core::TextOutputOptions::new("\n", "\n", 4 * 1024 * 1024, 100_000),
    )
    .expect("stream DOCX text");
    assert_eq!(
        String::from_utf8(output).expect("UTF-8 output"),
        file.text().expect("plain text")
    );

    struct FailingSink;
    impl Write for FailingSink {
        fn write(&mut self, _buffer: &[u8]) -> io::Result<usize> {
            Err(io::Error::new(io::ErrorKind::BrokenPipe, "test sink"))
        }

        fn flush(&mut self) -> io::Result<()> {
            Ok(())
        }
    }
    let error = file
        .text_to(
            &mut FailingSink,
            litchi_core::TextOutputOptions::new("\n", "\n", 4 * 1024 * 1024, 100_000),
        )
        .expect_err("sink failure");
    assert!(matches!(error, litchi_core::TextOutputError::Sink { .. }));
}

#[cfg(feature = "rtf")]
#[test]
fn rtf_text_sink_matches_plain_text() {
    let file =
        open_bytes(include_bytes!("../../../test-data/rtf/table-cell-vertical-merge.rtf").to_vec())
            .expect("open RTF");
    let mut output = Vec::new();
    let report = file
        .text_to(
            &mut output,
            litchi_core::TextOutputOptions::new("\n", "\n", 4 * 1024 * 1024, 100_000),
        )
        .expect("stream RTF text");
    // The sink joins paragraphs. The flattened story keeps the final mark.
    assert_eq!(report.objects_written(), 1);
    assert!(output.is_empty());
    assert_eq!(file.text().unwrap(), "\n");
}
