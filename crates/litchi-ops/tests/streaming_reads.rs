//! Lazy family-view and bounded text-sink coverage.

use litchi_ops::open_bytes;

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
    assert_eq!(paragraphs.len(), expected);
    let first = paragraphs
        .next()
        .expect("first item")
        .expect("first paragraph");
    assert!(!first.text().expect("paragraph text").is_empty());
    assert_eq!(paragraphs.len(), expected.saturating_sub(1));
    let tables = view.tables_iter().expect("table iterator");
    assert_eq!(tables.count(), view.tables().expect("tables").len());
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
}
