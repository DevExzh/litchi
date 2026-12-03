//! List labels in a binary Word table and the surrounding paragraphs.
#![cfg(all(feature = "doc", feature = "markdown"))]

use litchi_doc::writer::{ListFormatOverride, ListLevel, ListStructure, NumberFormat};
use litchi_doc::{Builder, CharacterFormatting, Element, ParagraphFormatting};
use litchi_markdown::{MarkdownOptions, TableStyle, ToMarkdown};

fn runs(text: &str) -> Vec<(String, CharacterFormatting)> {
    vec![(text.to_owned(), CharacterFormatting::default())]
}

fn list(index: u16) -> ParagraphFormatting {
    ParagraphFormatting {
        ilfo: Some(index),
        ilvl: Some(0),
        ..ParagraphFormatting::default()
    }
}

fn builder_with_lists() -> Builder {
    let mut builder = Builder::new();
    for (id, format, marker) in [
        (1, NumberFormat::Arabic, "%1."),
        (2, NumberFormat::Bullet, "•"),
    ] {
        let mut definition = ListStructure::new(id);
        let mut level = ListLevel::new(1, format);
        level.number_text = marker.to_owned();
        definition.add_level(level);
        builder.add_list(definition);
        builder.add_list_override(ListFormatOverride::new(id, id));
    }
    builder
}

fn table_document() -> Builder {
    let mut builder = builder_with_lists();
    builder.add_paragraph_runs(runs("Before"), list(1)).unwrap();
    let table = builder.add_table_in_flow(2, 2).unwrap();
    builder
        .set_table_cell_paragraph_runs(table, 0, 0, runs("First"), list(1))
        .unwrap();
    builder
        .append_table_cell_paragraph_runs(table, 0, 0, runs("Second"), list(1))
        .unwrap();
    builder
        .set_table_cell_paragraph_runs(table, 0, 1, runs("Bullet | text"), list(2))
        .unwrap();
    builder
        .add_nested_table_in_cell(table, 0, 1, 1, 1)
        .unwrap()
        .set_cell_paragraph_runs(0, 0, runs("Nested"), list(1))
        .unwrap();
    builder
        .set_table_cell_paragraph_runs(table, 1, 0, runs("Next row"), list(1))
        .unwrap();
    builder.set_table_cell_text(table, 1, 1, "Plain").unwrap();
    builder.add_paragraph_runs(runs("After"), list(1)).unwrap();
    builder
}

#[test]
fn labels_follow_cells_and_nested_paragraphs_in_story_order() {
    let pkg = table_document().build().unwrap();
    let elements = pkg.document().elements_with_list_labels().unwrap();
    let before = elements
        .first()
        .unwrap()
        .label
        .as_ref()
        .unwrap()
        .as_ref()
        .unwrap();
    assert_eq!(before.text(), "1.");
    let Element::Table(table) = &elements[1].element else {
        panic!("expected table")
    };
    assert!(elements[1].label.is_none());
    let mut labeled = Vec::new();
    for row in table.rows().unwrap() {
        for cell in row.cells().unwrap() {
            for p in cell.paragraphs_including_nested() {
                if let Some(label) = p.list_label() {
                    labeled.push((
                        p.text().unwrap().to_owned(),
                        label.as_ref().unwrap().text().to_owned(),
                    ));
                }
            }
        }
    }
    assert_eq!(
        labeled,
        [
            ("First", "2."),
            ("Second", "3."),
            ("Bullet | text", "•"),
            ("Nested", "4."),
            ("Next row", "5.")
        ]
        .map(|(p, l)| (p.to_owned(), l.to_owned()))
    );
    let after = elements
        .last()
        .unwrap()
        .label
        .as_ref()
        .unwrap()
        .as_ref()
        .unwrap();
    assert_eq!(after.text(), "6.");
}

#[test]
fn markdown_shows_cell_labels_in_pipe_and_html_tables() {
    let bytes = table_document().build().unwrap().to_bytes().unwrap();
    let file = litchi_ops::open_bytes(bytes).unwrap();
    let markdown = file.to_markdown().unwrap();
    assert!(
        markdown.contains("| 2\\. First 3\\. Second | • Bullet \\| text 4\\. Nested"),
        "{markdown}"
    );
    assert!(markdown.contains("| 5\\. Next row | Plain |"), "{markdown}");
    assert!(markdown.contains("6. After"), "{markdown}");
    let html = file
        .to_markdown_with_options(&MarkdownOptions::new().with_table_style(TableStyle::MinimalHtml))
        .unwrap();
    assert!(
        html.contains("2. First") && html.contains("3. Second"),
        "{html}"
    );
    assert!(
        html.contains("• Bullet | text") && html.contains("4. Nested"),
        "{html}"
    );
}

#[test]
fn an_unresolved_cell_label_reports_the_same_error_as_a_body_label() {
    let mut builder = Builder::new();
    let table = builder.add_table(1, 1).unwrap();
    builder
        .set_table_cell_paragraph_runs(table, 0, 0, runs("Missing list"), list(7))
        .unwrap();
    let pkg = builder.build().unwrap();
    let elements = pkg.document().elements_with_list_labels().unwrap();
    let Element::Table(table) = &elements[0].element else {
        panic!("expected table")
    };
    let cell = table.cell(0, 0).unwrap().unwrap();
    assert!(matches!(
        cell.paragraphs().unwrap()[0].list_label(),
        Some(Err(
            litchi_doc::parts::numbering::ListLabelError::MissingDefinition {
                list_format_override: 7
            }
        ))
    ));
    let err = litchi_ops::open_bytes(pkg.to_bytes().unwrap())
        .unwrap()
        .to_markdown()
        .unwrap_err();
    assert_eq!(err.code(), litchi_ops::Code::UnsupportedElement);
}

#[test]
fn only_the_owning_cells_of_a_merge_advance_the_list() {
    use litchi_doc::parts::tap::VerticalMergeStatus;
    use litchi_doc::writer::{TableCell, TableRow};

    let mut builder = builder_with_lists();
    builder.add_paragraph_runs(runs("Before"), list(1)).unwrap();
    let table = builder.add_table_in_flow(2, 3).unwrap();
    for (row, texts) in [["Left", "", "Top"], ["Bottom left", "Middle", ""]]
        .iter()
        .enumerate()
    {
        let mut formatting = TableRow::default();
        for (column, text) in texts.iter().enumerate() {
            builder
                .set_table_cell_paragraph_runs(table, row, column, runs(text), list(1))
                .unwrap();
            formatting.cells.push(TableCell {
                width: 1800,
                merged: row == 0 && column == 1,
                vertical_merge: match (row, column) {
                    (0, 2) => VerticalMergeStatus::First,
                    (1, 2) => VerticalMergeStatus::Merged,
                    _ => VerticalMergeStatus::None,
                },
                ..TableCell::default()
            });
        }
        builder
            .set_table_row_formatting(table, row, formatting)
            .unwrap();
    }
    builder
        .add_nested_table_in_cell(table, 0, 1, 1, 1)
        .unwrap()
        .set_cell_paragraph_runs(0, 0, runs("Covered nested paragraph"), list(1))
        .unwrap();
    builder.add_paragraph_runs(runs("After"), list(1)).unwrap();
    let pkg = builder.build().unwrap();
    let doc = pkg.document();
    let mut resolver = doc.list_label_resolver();
    let mut stream = Vec::new();
    for p in doc.paragraphs_iter() {
        let p = p.unwrap();
        if let Some(label) = resolver.resolve(&p).unwrap() {
            stream.push((p.text().unwrap().to_owned(), label.text().to_owned()));
        }
    }
    assert_eq!(
        stream,
        [
            ("Before", "1."),
            ("Left", "2."),
            ("Top", "3."),
            ("Bottom left", "4."),
            ("Middle", "5."),
            ("After", "6.")
        ]
        .map(|(p, l)| (p.to_owned(), l.to_owned()))
    );
    let markdown = litchi_ops::open_bytes(pkg.to_bytes().unwrap())
        .unwrap()
        .to_markdown()
        .unwrap();
    assert!(!markdown.contains("Covered nested paragraph"), "{markdown}");
    assert!(markdown.contains("6. After"), "{markdown}");
}
