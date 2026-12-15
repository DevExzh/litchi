//! Writer list markers and frame text in a reopened Word document.
#![cfg(feature = "odt")]

use litchi_convert::{FileFormat, Options, convert};
use litchi_docx::{Package, list::ListMarker};

fn to_docx(source: &[u8]) -> Package {
    let result = convert(source, FileFormat::Docx, &Options::new()).unwrap();
    Package::from_bytes(&result.output).unwrap()
}

#[test]
fn docx_numbering_reproduces_writer_labels_without_prefixing_run_text() {
    let source = include_bytes!("../../../test-data/odf/odt/list-counters.fodt");
    let pkg = to_docx(source);
    let doc = pkg.document().unwrap();
    let items = doc.list_items().unwrap();
    let markers: Vec<_> = items
        .iter()
        .map(|i| match &i.marker {
            ListMarker::Text(text) => text.as_str(),
            _ => panic!("expected generated counter"),
        })
        .collect();
    assert_eq!(
        markers,
        [
            "I.", "(C)", "C.ii.", "C.ii.1:", "C.iv.", "(D)", "D.ii.", "I.1.", "(E)", "(C)", "6.",
            "V.", "V.1.", "VI.", "7.", "8."
        ]
    );
    assert_eq!(items[1].text, "Alpha");
    assert_eq!(items[10].text, "New style");
    let (model, _) = litchi_docx::compose::read(&pkg).unwrap();
    let restart = model
        .body
        .iter()
        .find_map(|b| {
            let litchi_docx::compose::Block::Paragraph(p) = b else {
                return None;
            };
            match p.inlines.first()? {
                litchi_docx::compose::Inline::Text { text, .. } if text == "Restart" => {
                    p.props.numbering?.instance
                },
                _ => None,
            }
        })
        .unwrap();
    assert_eq!(model.numbering.instances[restart].start_overrides, [(0, 3)]);
}

#[test]
fn docx_keeps_nested_caption_and_table_text_in_the_frame_story() {
    let pkg = to_docx(include_bytes!(
        "../../../test-data/odf/odt/frame-content.fodt"
    ));
    let text = pkg.document().unwrap().text().unwrap();
    assert!(
        text.contains("Before after\nNested caption\nNext line\nWest\tEast\nEnd of frame"),
        "{text:?}"
    );
    assert_eq!(text.matches("Nested caption").count(), 1);
}

#[test]
fn docx_keeps_the_display_of_uncached_fixed_dates_and_numeric_cells() {
    let pkg = to_docx(include_bytes!(
        "../../../test-data/odf/odt/uncached-values.fodt"
    ));
    let (doc, _) = litchi_docx::compose::read(&pkg).unwrap();
    use litchi_docx::compose::{Block, Inline};
    let [Block::Paragraph(p), Block::Table(table), ..] = &doc.body[..] else {
        panic!("expected a date and a table")
    };
    let text = |p: &litchi_docx::compose::Paragraph| {
        p.inlines
            .iter()
            .filter_map(|i| match i {
                Inline::Text { text, .. } => Some(text.as_str()),
                _ => None,
            })
            .collect::<String>()
    };
    assert_eq!(text(p), "Day 2025-04-06");
    let cells = table.rows[0]
        .cells
        .iter()
        .map(|cell| {
            let Block::Paragraph(p) = &cell.blocks[0] else {
                panic!("expected a value")
            };
            text(p)
        })
        .collect::<Vec<_>>();
    assert_eq!(cells, ["9,876.50", "12.5%"]);
}
