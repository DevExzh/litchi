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
fn nested_rows_with_depth_after_the_row_flag_keep_all_markdown_numbers() {
    use litchi_cfb::{SameLengthStreamSplice, SharedOleFile};
    use litchi_doc::sprm_operations::{SPRM_P_F_INNER_TTP, SPRM_P_ITAP};
    use std::sync::Arc;

    let mut builder = builder_with_lists();
    let table = builder.add_table(1, 1).unwrap();
    let mut inner = builder.add_nested_table_in_cell(table, 0, 0, 2, 1).unwrap();
    inner
        .set_cell_paragraph_runs(0, 0, runs("First"), list(1))
        .unwrap();
    inner
        .set_cell_paragraph_runs(1, 0, runs("Second"), list(1))
        .unwrap();
    let bytes = builder.build().unwrap().to_bytes().unwrap();
    let source = Arc::new(litchi_core::OwnedSource::new(bytes));
    let ole = SharedOleFile::open(source, Default::default()).unwrap();
    let word = ole.open_stream(&["WordDocument"]).unwrap();
    let depth = [SPRM_P_ITAP.to_le_bytes().as_slice(), &2i32.to_le_bytes()].concat();
    let row = [SPRM_P_F_INNER_TTP.to_le_bytes().as_slice(), &[1]].concat();
    let stored = [depth.as_slice(), &row].concat();
    let reordered = [row.as_slice(), &depth].concat();
    let splices: Vec<_> = word
        .windows(stored.len())
        .enumerate()
        .filter(|(_, bytes)| *bytes == stored)
        .map(|(offset, _)| {
            SameLengthStreamSplice::new(
                vec!["WordDocument".to_owned()],
                offset as u64,
                Arc::from(stored.as_slice()),
                Arc::from(reordered.as_slice()),
            )
        })
        .collect();
    assert!(!splices.is_empty());
    let plan = ole
        .plan_same_length_stream_splices(splices, Default::default())
        .unwrap();
    let mut bytes = Vec::new();
    plan.write_to(&mut bytes).unwrap();
    let file = litchi_ops::open_bytes(bytes).unwrap();
    let md = file.to_markdown().unwrap();
    assert!(
        md.contains("1\\. First") && md.contains("2\\. Second"),
        "{md}"
    );
    let html = file
        .to_markdown_with_options(&MarkdownOptions::new().with_table_style(TableStyle::MinimalHtml))
        .unwrap();
    assert!(
        html.contains("1. First") && html.contains("2. Second"),
        "{html}"
    );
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

/// Replace one unambiguous field in the WordDocument stream of a synthetic DOC.
fn with_word_bytes(pkg: &Package, before: &[u8], after: &[u8]) -> Package {
    use litchi_cfb::{SameLengthStreamSplice, SharedOleFile};
    use std::sync::Arc;
    let source = Arc::new(litchi_core::OwnedSource::new(pkg.to_bytes().unwrap()));
    let ole = SharedOleFile::open(source, Default::default()).unwrap();
    let word = ole.open_stream(&["WordDocument"]).unwrap();
    let mut offsets = word
        .windows(before.len())
        .enumerate()
        .filter(|(_, bytes)| *bytes == before);
    let offset = offsets.next().unwrap().0;
    assert!(offsets.next().is_none());
    let splice = SameLengthStreamSplice::new(
        vec!["WordDocument".to_owned()],
        offset as u64,
        Arc::from(before),
        Arc::from(after),
    );
    let mut bytes = Vec::new();
    ole.plan_same_length_stream_splices(vec![splice], Default::default())
        .unwrap()
        .write_to(&mut bytes)
        .unwrap();
    Package::from_bytes(&bytes).unwrap()
}

#[test]
fn reserved_levels_show_body_text_without_advancing_the_list() {
    use litchi_doc::ListLabelDefect;
    use litchi_doc::sprm_operations::{SPRM_P_ILFO, SPRM_P_ILVL};
    let binding = |level: u8| {
        [
            SPRM_P_ILVL.to_le_bytes().as_slice(),
            &[level],
            &SPRM_P_ILFO.to_le_bytes(),
            &1u16.to_le_bytes(),
        ]
        .concat()
    };
    for in_cell in [false, true] {
        let mut builder = builder_with_lists();
        builder.add_paragraph_runs(runs("Before"), list(1)).unwrap();
        let target = ParagraphFormatting {
            ilvl: Some(3),
            ..list(1)
        };
        if in_cell {
            let table = builder.add_table_in_flow(1, 1).unwrap();
            builder
                .set_table_cell_paragraph_runs(table, 0, 0, runs("Plain"), target)
                .unwrap();
        } else {
            builder.add_paragraph_runs(runs("Plain"), target).unwrap();
        }
        builder.add_paragraph_runs(runs("After"), list(1)).unwrap();
        let pkg = builder.build().unwrap();
        for level in 9..=11 {
            let repaired = with_word_bytes(&pkg, &binding(3), &binding(level));
            let md = check_repair(&repaired, ListLabelDefect::InvalidLevel);
            assert!(
                md.lines()
                    .any(|line| line == if in_cell { "| Plain |" } else { "Plain" }),
                "{md}"
            );
            assert!(md.contains("1. Before") && md.contains("2. After"), "{md}");
        }
        let skipped = with_word_bytes(&pkg, &binding(3), &binding(12));
        assert!(
            !skipped
                .document()
                .tolerance_report()
                .defects()
                .iter()
                .any(|d| d.defect == ListLabelDefect::InvalidLevel.into())
        );
    }
}

fn add_numbered_style(builder: &mut Builder) -> u16 {
    use litchi_doc::StyleKind;
    use litchi_doc::sprm_operations::{SPRM_P_ILFO, SPRM_P_ILVL};
    use litchi_doc::writer::stylesheet::StyleDefinition;
    let pap = [
        15u16.to_le_bytes().as_slice(),
        SPRM_P_ILVL.to_le_bytes().as_slice(),
        &[0],
        &SPRM_P_ILFO.to_le_bytes(),
        &1u16.to_le_bytes(),
    ]
    .concat();
    builder
        .add_style(
            StyleDefinition::new(StyleKind::Paragraph, "Steps")
                .with_property_sets(vec![pap, Vec::new()]),
        )
        .unwrap()
}

#[test]
fn an_invalid_override_continues_the_style_list_in_body_and_cells() {
    use litchi_doc::ListLabelDefect;
    let mut builder = builder_with_lists();
    let style = add_numbered_style(&mut builder);
    let binding = ParagraphFormatting {
        style_index: Some(style),
        ilvl: Some(2),
        ..list(17)
    };
    builder.add_paragraph_runs(runs("First"), list(1)).unwrap();
    builder
        .add_paragraph_runs(runs("Second"), binding.clone())
        .unwrap();
    let table = builder.add_table_in_flow(1, 1).unwrap();
    builder
        .set_table_cell_paragraph_runs(table, 0, 0, runs("Third"), binding)
        .unwrap();
    builder.add_paragraph_runs(runs("Fourth"), list(1)).unwrap();
    let pkg = builder.build().unwrap();
    let md = check_repair(&pkg, ListLabelDefect::MissingDefinition);
    for marker in ["1. First", "2. Second", "| 3\\. Third |", "4. Fourth"] {
        assert!(md.contains(marker), "{md}");
    }
}

#[test]
fn a_dangling_negative_override_cancels_the_inherited_rule() {
    for in_cell in [false, true] {
        let mut builder = builder_with_lists();
        let style = add_numbered_style(&mut builder);
        builder.add_paragraph_runs(runs("Before"), list(1)).unwrap();
        let cancelled = ParagraphFormatting {
            style_index: Some(style),
            ..list((-17i16) as u16)
        };
        if in_cell {
            let table = builder.add_table_in_flow(1, 1).unwrap();
            builder
                .set_table_cell_paragraph_runs(table, 0, 0, runs("Plain"), cancelled)
                .unwrap();
        } else {
            builder
                .add_paragraph_runs(runs("Plain"), cancelled)
                .unwrap();
        }
        builder.add_paragraph_runs(runs("After"), list(1)).unwrap();
        let pkg = builder.build().unwrap();
        let md = check_repair(&pkg, litchi_doc::ListLabelDefect::MissingDefinition);
        assert!(
            md.lines()
                .any(|line| line == if in_cell { "| Plain |" } else { "Plain" }),
            "{md}"
        );
        assert!(md.contains("1. Before") && md.contains("2. After"), "{md}");
    }
}

#[test]
fn a_joined_section_uses_the_source_run_that_supplied_its_list_binding() {
    let first = "First fragment";
    let mut builder = builder_with_lists();
    let style = add_numbered_style(&mut builder);
    builder
        .add_paragraph_runs(
            runs(first),
            ParagraphFormatting {
                style_index: Some(style),
                ..list(17)
            },
        )
        .unwrap();
    builder
        .add_section_break_at_cp(first.len() as u32 + 1)
        .unwrap();
    // The final paragraph mark has a directly applied bullet. The section
    // mark closes the first PAPX, which keeps the numbered paragraph style.
    builder
        .add_paragraph_runs(runs("Second fragment"), list(2))
        .unwrap();
    builder.add_paragraph_runs(runs("After"), list(1)).unwrap();
    let utf16 = |s: &str| {
        s.encode_utf16()
            .flat_map(u16::to_le_bytes)
            .collect::<Vec<_>>()
    };
    let pkg = with_word_bytes(
        &builder.build().unwrap(),
        &utf16("First fragment\r"),
        &utf16("First fragment\u{c}"),
    );
    let elements = pkg.document().elements_with_list_labels().unwrap();
    assert_eq!(elements.len(), 2);
    let Element::Paragraph(joined) = &elements[0].element else {
        panic!("expected joined paragraph")
    };
    assert_eq!(joined.text().unwrap(), "First fragment\u{c}Second fragment");
    assert_eq!(joined.properties().list_format_override, Some(17));
    assert_eq!(joined.list_label().unwrap().as_ref().unwrap().text(), "1.");
    let md = check_repair(&pkg, litchi_doc::ListLabelDefect::MissingDefinition);
    assert!(md.contains("2. After"), "{md}");
}

#[test]
fn inherited_numbering_uses_the_child_styles_level() {
    use litchi_doc::sprm_operations::{SPRM_P_ILFO, SPRM_P_ILVL};
    use litchi_doc::writer::stylesheet::StyleDefinition;
    use litchi_doc::{ListLabelDefect, StyleKind};

    let mut builder = Builder::new();
    let mut definition = ListStructure::new(7);
    for index in 1..=9 {
        let mut level = ListLevel::new(1, NumberFormat::LowerLetter);
        level.number_text = format!("%{index}.");
        definition.add_level(level);
    }
    builder.add_list(definition);
    builder.add_list_override(ListFormatOverride::new(7, 1));
    let style = |index: u16, name: &str, lfo: u16, level: u8| {
        // UpxPapx starts with istd. Style properties can store iLfo before iLvl.
        let pap = [
            &index.to_le_bytes()[..],
            &SPRM_P_ILFO.to_le_bytes(),
            &lfo.to_le_bytes(),
            &SPRM_P_ILVL.to_le_bytes(),
            &[level],
        ]
        .concat();
        StyleDefinition::new(StyleKind::Paragraph, name).with_property_sets(vec![pap, Vec::new()])
    };
    let parent = builder.add_style(style(15, "Steps", 1, 1)).unwrap();
    let child = builder
        .add_style(style(16, "Substeps", 5, 3).with_base_style(parent))
        .unwrap();
    for (text, index) in [
        ("First", parent),
        ("Second", child),
        ("Third", child),
        ("Fourth", parent),
    ] {
        builder
            .add_paragraph_runs(
                runs(text),
                ParagraphFormatting {
                    style_index: Some(index),
                    ..Default::default()
                },
            )
            .unwrap();
    }
    let pkg = builder.build().unwrap();
    check_repair(&pkg, ListLabelDefect::MissingDefinition);
    let items: Vec<_> = pkg
        .document()
        .elements_with_list_labels()
        .unwrap()
        .into_iter()
        .map(|e| {
            let label = e.label.unwrap().unwrap();
            (label.level(), label.text().to_owned())
        })
        .collect();
    assert_eq!(
        items,
        [(1, "a."), (3, "a."), (3, "b."), (1, "b.")].map(|(lvl, text)| (lvl, text.to_owned()))
    );
}

#[test]
fn detached_export_requires_or_uses_the_document_labels() {
    use litchi_ops::view::document::{Paragraph, Table};
    let pkg = table_document().build().unwrap();
    let doc = pkg.document();
    let raw = doc.elements().unwrap();
    let Element::Table(table) = &raw[1] else {
        panic!("expected table")
    };
    assert_eq!(
        Table::Doc(table.clone()).to_markdown().unwrap_err().code(),
        litchi_ops::Code::UnsupportedElement
    );
    let labeled = doc.elements_with_list_labels().unwrap();
    let Element::Paragraph(p) = &labeled[0].element else {
        panic!("expected paragraph")
    };
    assert!(
        Paragraph::Doc((**p).clone())
            .to_markdown()
            .unwrap()
            .contains("1. Before")
    );
    let Element::Table(table) = &labeled[1].element else {
        panic!("expected table")
    };
    assert!(
        Table::Doc(table.clone())
            .to_markdown()
            .unwrap()
            .contains("2\\. First")
    );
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

/// Replace bytes in the first stored LVL.
fn with_level_bytes(pkg: Package, offset: u64, before: &[u8], after: &[u8]) -> Package {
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
        u64::from(start) + u64::from(header_size) + offset,
        Arc::from(before),
        Arc::from(after),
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
        let pkg = with_level_bytes(one_list_item(in_cell, list(1), level), 6, &[0], &[1]);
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
fn a_short_override_count_keeps_definitions_only_when_writer_imports_them() {
    use litchi_doc::{AuxiliaryTableDefect, Defect};
    let pkg = one_list_item(false, list(1), ListLevel::new(1, NumberFormat::Arabic));
    let (fc, size) = pkg.document().fib().get_table_pointer(74).unwrap();
    let pointer = |length: u32| [fc.to_le_bytes(), length.to_le_bytes()].concat();
    for length in 1..=3 {
        let short = with_word_bytes(&pkg, &pointer(size), &pointer(length));
        let doc = short.document();
        if length == 1 {
            assert!(doc.list_tables().is_none());
            assert_eq!(
                projected_label(&short),
                Some(Err(ListLabelError::NoListTables))
            );
            assert!(
                doc.tolerance_report()
                    .defects()
                    .iter()
                    .any(|d| d.defect == Defect::AuxiliaryTable(AuxiliaryTableDefect::ListTables))
            );
        } else {
            let tables = doc.list_tables().unwrap();
            assert_eq!(tables.structures().len(), 1);
            assert!(tables.overrides().is_empty());
            assert!(doc.tolerance_report().defects().iter().any(|d| d.defect
                == Defect::AuxiliaryTable(AuxiliaryTableDefect::ListOverrides)
                && d.context == 74));
            assert_eq!(projected_label(&short), None);
        }
    }
}

#[test]
fn a_bad_position_keeps_later_placeholders_in_body_and_cells() {
    use litchi_doc::{Defect, ListTableDefect};
    for in_cell in [false, true] {
        let level = ListLevel::new(3, NumberFormat::Arabic);
        let pkg = with_level_bytes(one_list_item(in_cell, list(1), level), 6, &[1, 0], &[8, 1]);
        let doc = pkg.document();
        assert!(
            doc.tolerance_report()
                .defects()
                .iter()
                .any(|d| d.defect == Defect::ListTable(ListTableDefect::PlaceholderPosition))
        );
        let label = projected_label(&pkg).unwrap().unwrap();
        assert_eq!(label.arabic_marker(), Some((3, '.')));
        assert_eq!(label.text(), "3.");
        let md = litchi_ops::open_bytes(pkg.to_bytes().unwrap())
            .unwrap()
            .to_markdown()
            .unwrap();
        assert!(
            md.contains(if in_cell { "| 3\\. Item |" } else { "3. Item" }),
            "{md}"
        );
    }
}

#[test]
fn unreadable_list_text_still_refuses_body_and_cell_labels() {
    use litchi_doc::{AuxiliaryTableDefect, Defect};
    for in_cell in [false, true] {
        let pkg = one_list_item(in_cell, list(1), ListLevel::new(1, NumberFormat::Arabic));
        // The XST length now extends beyond the end of the LVL.
        let pkg = with_level_bytes(pkg, 28, &2u16.to_le_bytes(), &u16::MAX.to_le_bytes());
        assert!(
            pkg.document()
                .tolerance_report()
                .defects()
                .iter()
                .any(|d| d.defect == Defect::AuxiliaryTable(AuxiliaryTableDefect::ListTables))
        );
        assert_eq!(
            projected_label(&pkg),
            Some(Err(ListLabelError::NoListTables))
        );
        let err = litchi_ops::open_bytes(pkg.to_bytes().unwrap())
            .unwrap()
            .to_markdown()
            .unwrap_err();
        assert!(
            err.to_string()
                .contains(&ListLabelError::NoListTables.to_string()),
            "{err}"
        );
    }
}

#[test]
fn a_bullet_with_an_in_bounds_placeholder_is_repaired_in_body_and_cells() {
    use litchi_doc::{Defect, ListTableDefect};

    for in_cell in [false, true] {
        let level = ListLevel::new(1, NumberFormat::Bullet);
        let pkg = with_level_bytes(one_list_item(in_cell, list(1), level), 6, &[0], &[1]);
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
