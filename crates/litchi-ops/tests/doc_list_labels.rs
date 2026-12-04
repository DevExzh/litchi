//! List labels in a binary Word table and the surrounding paragraphs.
#![cfg(all(feature = "doc", feature = "markdown"))]

use litchi_doc::parts::numbering::{ListLabel, ListLabelError};
use litchi_doc::writer::{ListFormatOverride, ListLevel, ListStructure, NumberFormat};
use litchi_doc::{Builder, CharacterFormatting, Element, Package, ParagraphFormatting};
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

fn one_list_item(in_cell: bool, formatting: ParagraphFormatting, level: ListLevel) -> Package {
    let mut builder = Builder::new();
    let mut definition = ListStructure::new(1);
    definition.add_level(level);
    builder.add_list(definition);
    builder.add_list_override(ListFormatOverride::new(1, 1));
    if in_cell {
        let table = builder.add_table(1, 1).unwrap();
        builder
            .set_table_cell_paragraph_runs(table, 0, 0, runs("Item"), formatting)
            .unwrap();
    } else {
        builder
            .add_paragraph_runs(runs("Item"), formatting)
            .unwrap();
    }
    builder.build().unwrap()
}

fn projected_label(pkg: &Package) -> Option<Result<ListLabel, ListLabelError>> {
    let item = pkg
        .document()
        .elements_with_list_labels()
        .unwrap()
        .remove(0);
    match item.element {
        Element::Paragraph(_) => item.label,
        Element::Table(table) => {
            let cell = table.cell(0, 0).unwrap().unwrap();
            cell.paragraphs().unwrap()[0].list_label().cloned()
        },
    }
}

fn check_repair(pkg: &Package, defect: litchi_doc::ListLabelDefect) -> String {
    use litchi_doc::Defect;
    let file = litchi_ops::open_bytes(pkg.to_bytes().unwrap()).unwrap();
    let before = file.tolerance_report().unwrap();
    let md = file.to_markdown().unwrap();
    let litchi_ops::ToleranceReport::Doc(report) = before else {
        panic!("expected DOC report")
    };
    assert!(
        report
            .defects()
            .iter()
            .any(|d| d.defect == Defect::ListLabel(defect))
    );
    let litchi_ops::ToleranceReport::Doc(after) = file.tolerance_report().unwrap() else {
        panic!("expected DOC report")
    };
    assert_eq!(report, after);
    md
}

#[test]
fn missing_list_levels_and_overrides_are_repaired_in_body_and_cells() {
    use litchi_doc::ListLabelDefect;
    for in_cell in [false, true] {
        let mut missing_level = list(1);
        missing_level.ilvl = Some(1);
        let pkg = one_list_item(
            in_cell,
            missing_level,
            ListLevel::new(3, NumberFormat::UpperRoman),
        );
        let md = check_repair(&pkg, ListLabelDefect::MissingLevel);
        assert!(
            md.contains(if in_cell { "| 1\\. Item |" } else { "1. Item" }),
            "{md}"
        );
        let label = projected_label(&pkg).unwrap().unwrap();
        assert_eq!((label.level(), label.text()), (1, "1."));
        let pkg = one_list_item(in_cell, list(2), ListLevel::new(1, NumberFormat::Arabic));
        assert_eq!(projected_label(&pkg), None);
        let md = check_repair(&pkg, ListLabelDefect::MissingDefinition);
        assert_eq!(
            md.lines().next(),
            Some(if in_cell { "| Item |" } else { "Item" })
        );
    }
}

#[test]
fn an_invalid_override_continues_the_style_list_in_body_and_cells() {
    use litchi_doc::sprm_operations::{SPRM_P_ILFO, SPRM_P_ILVL};
    use litchi_doc::writer::stylesheet::StyleDefinition;
    use litchi_doc::{ListLabelDefect, StyleKind};

    let mut builder = builder_with_lists();
    let pap = [SPRM_P_ILVL.to_le_bytes().as_slice(), &[0], &SPRM_P_ILFO.to_le_bytes(), &1u16.to_le_bytes()].concat();
    let style = builder.add_style(StyleDefinition::new(StyleKind::Paragraph, "Steps")
        .with_property_sets(vec![pap, Vec::new()])).unwrap();
    let binding = ParagraphFormatting { style_index: Some(style), ilvl: Some(2), ..list(17) };
    builder.add_paragraph_runs(runs("First"), list(1)).unwrap();
    builder.add_paragraph_runs(runs("Second"), binding.clone()).unwrap();
    let table = builder.add_table_in_flow(1, 1).unwrap();
    builder.set_table_cell_paragraph_runs(table, 0, 0, runs("Third"), binding).unwrap();
    builder.add_paragraph_runs(runs("Fourth"), list(1)).unwrap();
    let pkg = builder.build().unwrap();
    let md = check_repair(&pkg, ListLabelDefect::MissingDefinition);
    for marker in ["1. First", "2. Second", "| 3\\. Third |", "4. Fourth"] {
        assert!(md.contains(marker), "{md}");
    }
}

#[test]
fn unsupported_label_format_still_refuses_body_and_cells() {
    let error = ListLabelError::UnsupportedFormat {
        format: NumberFormat::Ganada,
    };
    for in_cell in [false, true] {
        let pkg = one_list_item(in_cell, list(1), ListLevel::new(1, NumberFormat::Ganada));
        assert_eq!(projected_label(&pkg), Some(Err(error.clone())));
        let err = litchi_ops::open_bytes(pkg.to_bytes().unwrap())
            .unwrap()
            .to_markdown()
            .unwrap_err();
        assert_eq!(err.code(), litchi_ops::Code::UnsupportedElement);
        assert!(err.to_string().contains(&error.to_string()), "{err}");
    }
}

/// Set the first LVLF.rgbxchNums entry to position one in the level text.
fn with_first_placeholder(pkg: Package) -> Package {
    use litchi_cfb::{SameLengthStreamSplice, SharedOleFile};
    use std::sync::Arc;

    let doc = pkg.document();
    let fib = doc.fib();
    let table = if fib.which_table_stream() {
        "1Table"
    } else {
        "0Table"
    };
    let (start, header_size) = fib.get_table_pointer(73).unwrap();
    let splice = SameLengthStreamSplice::new(
        vec![table.to_owned()],
        u64::from(start) + u64::from(header_size) + 6,
        Arc::from([0]),
        Arc::from([1]),
    );
    let source = Arc::new(litchi_core::OwnedSource::new(pkg.to_bytes().unwrap()));
    let ole = SharedOleFile::open(source, Default::default()).unwrap();
    let plan = ole
        .plan_same_length_stream_splices(vec![splice], Default::default())
        .unwrap();
    let mut bytes = Vec::new();
    plan.write_to(&mut bytes).unwrap();
    Package::from_bytes(&bytes).unwrap()
}

#[test]
fn placeholder_past_empty_text_keeps_list_tables_for_body_and_cells() {
    use litchi_doc::{Defect, ListTableDefect};

    for in_cell in [false, true] {
        let mut level = ListLevel::new(1, NumberFormat::Arabic);
        level.number_text.clear();
        let pkg = with_first_placeholder(one_list_item(in_cell, list(1), level));
        let doc = pkg.document();
        assert!(doc.list_tables().is_some());
        assert!(
            doc.tolerance_report()
                .defects()
                .iter()
                .any(|d| d.defect == Defect::ListTable(ListTableDefect::PlaceholderPosition))
        );
        assert_eq!(projected_label(&pkg).unwrap().unwrap().text(), "");
        let md = litchi_ops::open_bytes(pkg.to_bytes().unwrap())
            .unwrap()
            .to_markdown()
            .unwrap();
        assert_eq!(
            md.lines().next(),
            Some(if in_cell { "| Item |" } else { "Item" })
        );
    }
}

#[test]
fn a_bullet_with_an_in_bounds_placeholder_is_repaired_in_body_and_cells() {
    use litchi_doc::{Defect, ListTableDefect};

    for in_cell in [false, true] {
        let level = ListLevel::new(1, NumberFormat::Bullet);
        let pkg = with_first_placeholder(one_list_item(in_cell, list(1), level));
        assert!(
            pkg.document()
                .tolerance_report()
                .defects()
                .iter()
                .any(|d| d.defect == Defect::ListTable(ListTableDefect::BulletText))
        );
        assert_eq!(projected_label(&pkg).unwrap().unwrap().text(), "•");
        let md = litchi_ops::open_bytes(pkg.to_bytes().unwrap())
            .unwrap()
            .to_markdown()
            .unwrap();
        assert!(
            md.contains(if in_cell { "| • Item |" } else { "- Item" }),
            "{md}"
        );
    }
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
