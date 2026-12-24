//! Round trips, output validity and loss reporting of word conversion.

#![cfg(feature = "word")]

mod common;

use common::word::word_snapshot;
use litchi_convert::{Category, Error, FileFormat, OnLoss, Options, convert};

/// Snapshot fields a round trip through the other format may change, per
/// direction and fixture, with the reason.
const ROUND_TRIP_DIFFERENCES: &[(&str, &str, &str)] = &[
    (
        "word-math-navigation",
        "*",
        "equations and the TOC content control do not survive DOC",
    ),
    (
        "word-tables-layout",
        "sections",
        "the DOC writer produces one section",
    ),
    (
        "word-tables-layout",
        "footers",
        "a positional tab, which the DOCX text reader skips, becomes a plain tab in DOC",
    ),
    (
        "word-tables-layout",
        "body",
        "nested tables are flattened by the DOC writer",
    ),
    (
        "word-vector-diagram",
        "*",
        "drawings and SmartArt are dropped with findings",
    ),
    (
        "word-visual-objects",
        "*",
        "OLE objects, charts and text boxes are dropped with findings",
    ),
    (
        "word-mailmerge-fields",
        "fields",
        "nested field shape differs between the formats",
    ),
    (
        "word-tracked-moves",
        "body",
        "revisions are flattened to hidden deleted text in DOC",
    ),
    (
        "word-review-controls",
        "body",
        "revisions are flattened to hidden deleted text in DOC",
    ),
    (
        "word-layout-extensions",
        "*",
        "content controls are flattened in DOC",
    ),
];

fn tolerated(stem: &str, field: &str) -> bool {
    ROUND_TRIP_DIFFERENCES
        .iter()
        .any(|(fixture, name, _)| *fixture == stem && (*name == field || *name == "*"))
}

fn round_trip(from: FileFormat, via: FileFormat) {
    let mut failures = Vec::new();
    for pair in common::pairs(from, via) {
        let source = pair.source_bytes();
        let there = convert(&source, via, &Options::new())
            .unwrap_or_else(|error| panic!("{} -> {via:?}: {error:?}", pair.stem));
        let back = convert(&there.output, from, &Options::new())
            .unwrap_or_else(|error| panic!("{} -> {from:?}: {error:?}", pair.stem));
        let before = word_snapshot(&source, from);
        let after = word_snapshot(&back.output, from);
        for (field, left, right) in before.fields_differing(&after) {
            if !tolerated(&pair.stem, field) {
                failures.push(format!(
                    "{} {field}:\n  before: {left}\n  after:  {right}",
                    pair.stem
                ));
            }
        }
    }
    assert!(failures.is_empty(), "{}", failures.join("\n"));
}

#[test]
fn doc_round_trips_through_docx() {
    round_trip(FileFormat::Doc, FileFormat::Docx);
}

#[test]
fn docx_round_trips_through_doc() {
    round_trip(FileFormat::Docx, FileFormat::Doc);
}

#[test]
fn outputs_reopen_cleanly() {
    for pair in common::pairs(FileFormat::Doc, FileFormat::Docx) {
        let docx = convert(&pair.source_bytes(), FileFormat::Docx, &Options::new()).unwrap();
        let package = litchi_docx::Package::from_bytes(&docx.output).expect("DOCX reopens");
        let source: std::sync::Arc<dyn litchi_core::ReadAt> =
            std::sync::Arc::new(litchi_core::OwnedSource::from(docx.output.clone()));
        let report = litchi_docx::validation::validate_read_at(
            source,
            Default::default(),
            Default::default(),
            Default::default(),
        )
        .expect("DOCX validation runs");
        assert!(!report.has_errors(), "{}: {:?}", pair.stem, report.issues());
        let document = package.document().expect("DOCX document");
        assert!(document.tolerance_report().is_clean(), "{}", pair.stem);
    }
    for pair in common::pairs(FileFormat::Docx, FileFormat::Doc) {
        let doc = convert(&pair.source_bytes(), FileFormat::Doc, &Options::new()).unwrap();
        let package = litchi_doc::Package::from_bytes(&doc.output).expect("DOC reopens");
        let document = package.document();
        let tolerance = document.tolerance_report();
        assert!(tolerance.is_clean(), "{}: {tolerance:?}", pair.stem);
    }
}

#[test]
fn lossy_inputs_report_findings_and_fail_policy_refuses() {
    let pair = common::pairs(FileFormat::Docx, FileFormat::Doc)
        .into_iter()
        .find(|pair| pair.stem == "word-visual-objects")
        .expect("visual objects fixture");
    let converted = convert(&pair.source_bytes(), FileFormat::Doc, &Options::new()).unwrap();
    let report = &converted.report;
    assert!(
        report.findings_in(Category::Charts).next().is_some(),
        "{report:?}"
    );
    assert!(report.converted(Category::Images) > 0);
    let refused = convert(
        &pair.source_bytes(),
        FileFormat::Doc,
        &Options::new().on_loss(OnLoss::Fail),
    );
    assert!(matches!(refused, Err(Error::LossRefused { .. })));

    let pair = common::pairs(FileFormat::Doc, FileFormat::Docx)
        .into_iter()
        .find(|pair| pair.stem == "word-visual-objects")
        .expect("visual objects fixture");
    let converted = convert(&pair.source_bytes(), FileFormat::Docx, &Options::new()).unwrap();
    assert!(
        converted
            .report
            .findings_in(Category::EmbeddedObjects)
            .next()
            .is_some()
    );
    let refused = convert(
        &pair.source_bytes(),
        FileFormat::Docx,
        &Options::new().on_loss(OnLoss::Fail),
    );
    assert!(matches!(refused, Err(Error::LossRefused { .. })));
}

#[test]
fn plain_text_converts_losslessly_both_ways() {
    let mut builder = litchi_doc::Builder::new();
    builder.add_paragraph("Plain text").unwrap();
    let bytes = builder.build().unwrap().to_bytes().unwrap();
    let docx = convert(
        &bytes,
        FileFormat::Docx,
        &Options::new().on_loss(OnLoss::Fail),
    )
    .unwrap();
    let back = convert(&docx.output, FileFormat::Doc, &Options::new()).unwrap();
    assert_eq!(
        litchi_doc::Package::from_bytes(&back.output)
            .unwrap()
            .document()
            .text()
            .unwrap()
            .trim(),
        "Plain text"
    );
}

#[test]
fn the_word_hyperlink_directory_reports_its_omission_from_extended_properties() {
    let pair = common::pairs(FileFormat::Doc, FileFormat::Docx)
        .into_iter()
        .find(|pair| pair.stem == "word-text-structure")
        .unwrap();
    let converted = convert(&pair.source_bytes(), FileFormat::Docx, &Options::new()).unwrap();
    assert_eq!(
        converted.report.findings(),
        &[litchi_convert::Finding::dropped(
            Category::Metadata,
            litchi_convert::Location::Document,
            litchi_convert::Reason::NotYetSupported
        )]
    );
}

#[test]
fn doc_picture_alternative_text_reaches_docx() {
    let path = common::corpus_root().join("word/word-visual-objects.doc");
    let converted = convert(&common::read(&path), FileFormat::Docx, &Options::new()).unwrap();
    let package = litchi_docx::Package::from_bytes(&converted.output).unwrap();
    let xml = String::from_utf8_lossy(package.document().unwrap().part().xml_bytes()).into_owned();
    for description in [
        "INLINE_ALT_007: abstract JPEG with overlapping colored curves.",
        "FLOATING_ALT_007: synthetic PNG poster anchored at middle right with square wrapping.",
    ] {
        assert!(
            xml.contains(&format!("descr=\"{description}\"")),
            "{description}"
        );
    }
}

#[test]
fn a_doc_page_number_character_becomes_a_page_field() {
    // Word 6.0: each footer holds the current page number special character.
    let path = common::corpus_root().join("../govdocs1/doc/483117.doc");
    let converted = convert(&common::read(&path), FileFormat::Docx, &Options::new()).unwrap();
    let package = litchi_docx::Package::from_bytes(&converted.output).unwrap();
    let footers = package.document().unwrap().footers().unwrap();
    assert!(!footers.is_empty());
    for footer in &footers {
        let xml = String::from_utf8_lossy(footer.xml_bytes());
        assert!(xml.contains(" PAGE </w:instrText>"), "{xml}");
        assert!(!xml.contains('\0'));
    }
}

#[test]
fn word95_associated_strings_become_docx_core_properties() {
    // A Macintosh Word 95 file. Its property set stores properties at
    // offsets that are not multiples of 4: litchi's property-set reader, like
    // LibreOffice, reads no title or author from it, while olefile reads the
    // same title and authors that the associated strings hold. The values
    // are asserted, not their source, so the test holds either way.
    let path = common::corpus_root().join("../govdocs1/doc/532241.doc");
    let converted = convert(&common::read(&path), FileFormat::Docx, &Options::new()).unwrap();
    let package = litchi_docx::Package::from_bytes(&converted.output).unwrap();
    let props = package.metadata().unwrap();
    assert_eq!(props.title.as_deref(), Some("HST AO Addendum"));
    assert_eq!(props.author.as_deref(), Some("Code S"));
    assert_eq!(props.last_modified_by.as_deref(), Some("Code S"));
}

#[test]
fn doc_macros_are_reported_for_docx() {
    let path = common::corpus_root().join("word/word-recorded-macro.doc");
    let converted = convert(&common::read(&path), FileFormat::Docx, &Options::new()).unwrap();
    let package = litchi_docx::Package::from_bytes(&converted.output).unwrap();
    assert!(package.vba().unwrap().is_some(), "{:?}", converted.report);
}

#[test]
fn equations_are_carried_from_docx_to_doc() {
    let doc_pair = common::pairs(FileFormat::Docx, FileFormat::Doc)
        .into_iter()
        .find(|pair| pair.stem == "word-math-navigation")
        .expect("equation fixture pair");
    let doc = convert(&doc_pair.source_bytes(), FileFormat::Doc, &Options::new()).unwrap();
    assert!(
        doc.report.converted(Category::Equations) > 0,
        "{:?}",
        doc.report
    );
    let package = litchi_doc::Package::from_bytes(&doc.output).expect("DOC reopens");
    let document = package.document();
    assert!(
        document
            .body_blocks()
            .expect("DOC blocks")
            .elements()
            .expect("DOC elements")
            .into_iter()
            .any(|element| match element {
                litchi_doc::Element::Paragraph(paragraph) => paragraph
                    .runs()
                    .expect("DOC runs")
                    .iter()
                    .any(litchi_doc::Run::has_mtef_equation),
                litchi_doc::Element::Table(_) => false,
            })
    );
}

#[test]
fn equation_limits_are_forwarded_to_docx_reader() {
    let pair = common::pairs(FileFormat::Docx, FileFormat::Doc)
        .into_iter()
        .find(|pair| pair.stem == "word-math-navigation")
        .expect("equation fixture pair");
    let limited = litchi_equation::Limits::new(1, 1, 1).expect("positive equation limits");
    let converted = convert(
        &pair.source_bytes(),
        FileFormat::Doc,
        &Options::new().equation_limits(limited),
    )
    .expect("equation fallback remains a valid DOC conversion");
    assert!(
        converted
            .report
            .findings_in(Category::Equations)
            .next()
            .is_some(),
        "tight equation limits must produce an equation finding: {:?}",
        converted.report
    );
    let refused = convert(
        &pair.source_bytes(),
        FileFormat::Doc,
        &Options::new()
            .equation_limits(limited)
            .on_loss(OnLoss::Fail),
    );
    assert!(matches!(refused, Err(Error::LossRefused { .. })));
}

#[test]
fn docx_to_doc_preserves_multiple_sections() {
    let pair = common::pairs(FileFormat::Docx, FileFormat::Doc)
        .into_iter()
        .find(|pair| pair.stem == "word-tables-layout")
        .expect("multi-section fixture pair");
    let converted = convert(&pair.source_bytes(), FileFormat::Doc, &Options::new()).unwrap();
    let package = litchi_doc::Package::from_bytes(&converted.output).expect("DOC reopens");
    assert!(package.document().sections().len() >= 2);
}

#[test]
fn section_headers_follow_the_document_even_page_setting() {
    use litchi_docx::compose::{self, Block, HeaderFooterSet, Inline, Paragraph, Section};
    let story = |label: &str| {
        vec![Block::Paragraph(Paragraph {
            inlines: vec![Inline::Text {
                text: label.to_owned(),
                props: Default::default(),
            }],
            ..Default::default()
        })]
    };
    for (enabled, even_footer) in [(true, true), (true, false), (false, true)] {
        let mut model = compose::Document::default();
        model.settings.even_and_odd_headers = enabled;
        model.body = story("Body");
        model.sections.push(Section {
            end: 1,
            props: Default::default(),
            headers: HeaderFooterSet {
                default: Some(story("Odd header")),
                ..Default::default()
            },
            footers: HeaderFooterSet {
                even: even_footer.then(|| story("Even footer")),
                ..Default::default()
            },
        });
        let bytes = compose::write(&model).unwrap().package.to_bytes().unwrap();
        let strict = Options::new().on_loss(OnLoss::Fail);
        let doc = convert(&bytes, FileFormat::Doc, &strict).unwrap();
        let reader = litchi_doc::Package::from_bytes(&doc.output)
            .unwrap()
            .document();
        let properties = reader.document_properties().unwrap().unwrap();
        assert_eq!(properties.base().facing_pages(), enabled);
        let docx = convert(&doc.output, FileFormat::Docx, &Options::new()).unwrap();
        let reopened = litchi_docx::Package::from_bytes(&docx.output).unwrap();
        let (round_trip, _) = compose::read(&reopened).unwrap();
        assert_eq!(round_trip.settings.even_and_odd_headers, enabled);
        assert_eq!(round_trip.sections[0].footers.even.is_some(), even_footer);
    }
}

#[test]
fn decimal_zero_page_fields_keep_the_stored_format_across_word_versions() {
    use litchi_doc::parts::numbering::NumberFormat;
    use litchi_docx::compose::{
        self, Block, HeaderFooterSet, Inline, Paragraph, Section, SectionProps,
    };

    // A consumer can redisplay the PAGE field differently on DOC import.
    // Check the stored format independently of the cached result.
    let page = Block::Paragraph(Paragraph {
        inlines: vec![
            Inline::FieldBegin(Default::default()),
            Inline::FieldCode {
                code: " PAGE ".into(),
                props: Default::default(),
            },
            Inline::FieldSeparator(Default::default()),
            Inline::Text {
                text: "07".into(),
                props: Default::default(),
            },
            Inline::FieldEnd(Default::default()),
        ],
        ..Default::default()
    });
    let footer = Block::Paragraph(Paragraph {
        inlines: vec![Inline::Text {
            text: "Footer".into(),
            props: Default::default(),
        }],
        ..Default::default()
    });
    let mut document = compose::Document::default();
    document.body.push(Block::Paragraph(Paragraph::default()));
    document.sections.push(Section {
        end: 1,
        props: SectionProps {
            title_page: true,
            page_number_start: Some(7),
            page_number_format: Some(compose::NumberFormat(22)),
            ..Default::default()
        },
        headers: HeaderFooterSet {
            first: Some(vec![page]),
            ..Default::default()
        },
        footers: HeaderFooterSet {
            default: Some(vec![footer]),
            ..Default::default()
        },
    });
    let source = compose::write(&document)
        .unwrap()
        .package
        .to_bytes()
        .unwrap();
    let strict = Options::new().on_loss(OnLoss::Fail);
    let binary = convert(&source, FileFormat::Doc, &strict).unwrap();
    let doc = litchi_doc::Package::from_bytes(&binary.output)
        .unwrap()
        .document();
    let numbering = &doc.sections()[0].page_numbering;
    assert_eq!(numbering.number_format, NumberFormat::DecimalZero);
    assert!(numbering.restart);
    assert_eq!(numbering.start_at, 7);
    let result = convert(&binary.output, FileFormat::Docx, &Options::new()).unwrap();
    let package = litchi_docx::Package::from_bytes(&result.output).unwrap();
    let (reopened, _) = compose::read(&package).unwrap();
    assert_eq!(
        reopened.sections[0].props.page_number_format,
        Some(compose::NumberFormat(22))
    );
    assert_eq!(reopened.sections[0].props.page_number_start, Some(7));
}

#[test]
fn section_page_numbers_and_direction_survive_docx_round_trip() {
    use litchi_core::Position;
    use litchi_doc::body_text::SectionValue;
    use litchi_doc::parts::numbering::NumberFormat;

    let mut builder = litchi_doc::Builder::new();
    builder.add_paragraph("First").unwrap();
    builder.add_paragraph("Second").unwrap();
    builder.add_section_break_at_cp(6).unwrap();
    let package = builder.build().unwrap();
    let mut edit = package.edit().unwrap();
    edit.set_section_values(
        Position::new(1),
        &[
            SectionValue::PageNumberStart(Some(17)),
            SectionValue::PageNumberFormat(NumberFormat::UpperRoman),
            SectionValue::RightToLeft(true),
        ],
    )
    .unwrap();
    let source = edit.commit().unwrap().into_package().to_bytes().unwrap();
    let docx = convert(&source, FileFormat::Docx, &Options::new()).unwrap();
    let reopened = litchi_docx::Package::from_bytes(&docx.output).unwrap();
    let (model, _) = litchi_docx::compose::read(&reopened).unwrap();
    assert_eq!(model.sections[1].props.page_number_start, Some(17));
    assert!(model.sections[1].props.right_to_left);
    let doc = convert(&docx.output, FileFormat::Doc, &Options::new()).unwrap();
    let document = litchi_doc::Package::from_bytes(&doc.output)
        .unwrap()
        .document();
    let sections = document.sections();
    assert_eq!(sections.len(), 2);
    assert!(!sections[0].page_numbering.restart);
    assert!(!sections[0].behavior.right_to_left);
    assert!(sections[1].page_numbering.restart);
    assert_eq!(sections[1].page_numbering.start_at, 17);
    assert_eq!(
        sections[1].page_numbering.number_format,
        NumberFormat::UpperRoman
    );
    assert!(sections[1].behavior.right_to_left);
}

#[test]
fn doc_custom_timestamps_round_trip_and_binary_properties_report_loss() {
    use litchi_convert::{Finding, Location, Reason};
    use litchi_ole_common::property_set::{Value, summary_information::FileTime};

    let stamp = FileTime::from_raw(132_223_104_001_234_567);
    let mut builder = litchi_doc::Builder::new();
    builder.add_paragraph("Text").unwrap();
    let properties = builder.summary_properties_mut();
    properties
        .set_user_defined("Reviewed", Value::Filetime(stamp.raw()))
        .unwrap();
    properties
        .set_user_defined("Attachment", Value::Blob(vec![1, 2, 3]))
        .unwrap();
    let base = "https://example.invalid/資料/";
    let blob = base
        .encode_utf16()
        .chain([0])
        .flat_map(u16::to_le_bytes)
        .collect();
    properties
        .set_user_defined("_PID_LINKBASE", Value::Blob(blob))
        .unwrap();
    properties
        .set_user_defined("_PID_GUID", Value::Blob(vec![]))
        .unwrap();
    let source = builder.build().unwrap().to_bytes().unwrap();
    let docx = convert(&source, FileFormat::Docx, &Options::new()).unwrap();
    let loss = Finding::dropped(
        Category::Metadata,
        Location::Document,
        Reason::NotRepresentable,
    );
    assert!(docx.report.findings().contains(&loss));
    let reopened = litchi_docx::Package::from_bytes(&docx.output).unwrap();
    let (model, _) = litchi_docx::compose::read(&reopened).unwrap();
    assert_eq!(
        reopened
            .app_props()
            .unwrap()
            .unwrap()
            .hyperlink_base
            .as_deref(),
        Some(base)
    );
    let custom = model.custom_props.unwrap();
    assert!(!custom.contains("_PID_GUID"));
    assert_eq!(
        custom.get("Reviewed"),
        Some(&litchi_ooxml_common::custom::Value::Time(
            stamp.date_time().unwrap()
        ))
    );
    assert!(!custom.contains("Attachment"));
    let doc = convert(&docx.output, FileFormat::Doc, &Options::new()).unwrap();
    let custom = litchi_doc::Package::from_bytes(&doc.output)
        .unwrap()
        .property_sets()
        .unwrap()
        .user_defined_properties()
        .unwrap()
        .unwrap();
    let reserved =
        litchi_ole_common::property_set::user_defined::Properties::new(&custom, Default::default())
            .unwrap();
    assert_eq!(reserved.link_base().unwrap().unwrap().value(), base);
    assert_eq!(
        custom.find_named("Reviewed").unwrap().1,
        &Value::Filetime(stamp.raw())
    );
    assert!(
        matches!(convert(&source, FileFormat::Docx, &Options::new().on_loss(OnLoss::Fail)),
        Err(Error::LossRefused { finding }) if *finding == loss)
    );
}

#[test]
fn doc_builder_preserves_section_specific_headers() {
    let mut builder = litchi_doc::Builder::new();
    builder.add_paragraph("one").unwrap();
    builder.add_section_break_at_cp(4).unwrap();
    builder.add_paragraph("two").unwrap();
    builder
        .set_section_header_footer(
            0,
            litchi_doc::writer::SectionHeaderFooterKind::OddHeader,
            vec![litchi_doc::writer::HeaderFooterParagraph::plain("first")],
        )
        .unwrap();
    builder
        .set_section_header_footer(
            1,
            litchi_doc::writer::SectionHeaderFooterKind::OddHeader,
            vec![litchi_doc::writer::HeaderFooterParagraph::plain("second")],
        )
        .unwrap();
    let package = builder.build().unwrap();
    let document = package.document();
    let headers = document
        .header_footer_slots()
        .into_iter()
        .filter(|slot| {
            slot.kind() == litchi_doc::HeaderFooterType::OddPageHeader && !slot.is_empty()
        })
        .filter_map(|slot| {
            document
                .section_header_footer(slot.section(), slot.kind())
                .ok()
                .flatten()
                .map(|header| header.text().to_owned())
        })
        .collect::<Vec<_>>();
    assert_eq!(headers, ["first\r\r", "second\r\r"]);
}

#[test]
fn doc_builder_preserves_a_nested_table_in_a_cell() {
    let mut builder = litchi_doc::Builder::new();
    let outer = builder.add_table_in_flow(1, 1).unwrap();
    builder.set_table_cell_text(outer, 0, 0, "outer").unwrap();
    {
        let mut nested = builder.add_nested_table_in_cell(outer, 0, 0, 2, 2).unwrap();
        for row in 0..2 {
            for col in 0..2 {
                nested
                    .set_cell_paragraph_runs(
                        row,
                        col,
                        vec![(format!("inner-{row}-{col}"), Default::default())],
                        Default::default(),
                    )
                    .unwrap();
            }
        }
    }
    let package = builder.build().unwrap();
    let document = package.document();
    let paragraphs = document.paragraphs().unwrap();
    let inner = paragraphs
        .iter()
        .filter(|paragraph| paragraph.properties().table_depth() == 2)
        .collect::<Vec<_>>();
    assert_eq!(
        inner
            .iter()
            .map(|paragraph| paragraph.text().unwrap())
            .collect::<Vec<_>>(),
        ["inner-0-0", "inner-0-1", "", "inner-1-0", "inner-1-1", ""],
    );
    assert_eq!(
        inner
            .iter()
            .filter(|paragraph| paragraph.properties().inner_table_row_end)
            .count(),
        2,
    );
}

#[test]
fn doc_builder_preserves_multiple_nested_table_levels() {
    let mut builder = litchi_doc::Builder::new();
    let outer = builder.add_table_in_flow(1, 1).unwrap();
    let root = litchi_doc::writer::Builder::table_path(outer);
    let level_one = builder
        .add_nested_table_path_in_cell(&root, 0, 0, 1, 1)
        .unwrap();
    let level_two = builder
        .add_nested_table_path_in_cell(&level_one, 0, 0, 1, 1)
        .unwrap();
    let level_three = builder
        .add_nested_table_path_in_cell(&level_two, 0, 0, 1, 1)
        .unwrap();
    builder
        .set_table_path_cell_paragraph_runs(
            &level_three,
            0,
            0,
            vec![("deep".to_owned(), Default::default())],
            Default::default(),
        )
        .unwrap();
    let document = builder.build().unwrap().document();
    let deep = document
        .paragraphs()
        .unwrap()
        .into_iter()
        .find(|paragraph| paragraph.text().unwrap() == "deep")
        .expect("deep nested paragraph");
    assert_eq!(deep.properties().table_depth(), 4);
}

#[test]
fn doc_builder_preserves_formatted_note_runs() {
    let mut builder = litchi_doc::Builder::new();
    builder.add_paragraph("body").unwrap();
    let bold = litchi_doc::writer::CharacterFormatting {
        bold: Some(true),
        ..Default::default()
    };
    builder.add_footnote(
        litchi_doc::writer::FootnoteEntry::new(1, "plain", 1).with_runs(vec![
            ("bold".to_owned(), bold),
            (" plain".to_owned(), Default::default()),
        ]),
    );
    let package = builder.build().unwrap();
    let document = package.document();
    let note = &document.footnotes().unwrap()[0];
    assert_eq!(note.text(), "\u{2}bold plain\r");
    let runs = note.paragraphs().unwrap()[0].runs().unwrap();
    assert!(
        runs.iter()
            .any(|run| run.text().unwrap() == "bold" && run.bold() == Some(true))
    );
}

#[test]
fn doc_builder_preserves_formatted_comment_runs() {
    let mut builder = litchi_doc::Builder::new();
    builder.add_paragraph("body").unwrap();
    let italic = litchi_doc::writer::CharacterFormatting {
        italic: Some(true),
        ..Default::default()
    };
    builder.add_comment(
        litchi_doc::writer::CommentEntry::new(1, "plain", "Author", "A").with_runs(vec![
            ("italic".to_owned(), italic),
            (" plain".to_owned(), Default::default()),
        ]),
    );
    let package = builder.build().unwrap();
    let document = package.document();
    let comment = &document.comments().unwrap()[0];
    let runs = comment.paragraphs().unwrap()[0].runs().unwrap();
    assert!(
        runs.iter()
            .any(|run| run.text().unwrap() == "italic" && run.italic() == Some(true))
    );
}

#[test]
fn doc_builder_preserves_editing_protection_mode() {
    let mut builder = litchi_doc::Builder::new();
    builder.add_paragraph("protected").unwrap();
    builder
        .set_protection(litchi_doc::ProtectionSettings {
            form_fields: true,
            ..Default::default()
        })
        .unwrap();
    let document = builder.build().unwrap().document();
    let protection = document
        .document_properties()
        .unwrap()
        .unwrap()
        .base()
        .protection();
    assert!(protection.form_fields);
    assert!(!protection.comments_or_read_only);
    assert!(!protection.tracked_revisions);
}

#[test]
fn docx_notes_and_headers_keep_story_positions_in_both_directions() {
    let root = std::path::Path::new(env!("CARGO_MANIFEST_DIR"));
    for name in ["footnotes.docx", "endnotes.docx", "comment.docx"] {
        let bytes = std::fs::read(root.join("../../test-data/ooxml/docx").join(name)).unwrap();
        let source = litchi_docx::Package::from_bytes(&bytes).unwrap();
        let (model, _) = litchi_docx::compose::read(&source).unwrap();
        let source_notes = model.footnotes.len() + model.endnotes.len();
        assert!(source_notes > 0 || !model.comments.is_empty(), "{name}");
        let doc = convert(&bytes, FileFormat::Doc, &Options::new())
            .unwrap_or_else(|error| panic!("{name}: {error:?}"));
        let package = litchi_doc::Package::from_bytes(&doc.output).unwrap();
        let document = package.document();
        let notes = document.footnotes().unwrap();
        let endnotes = document.endnotes().unwrap();
        assert_eq!(notes.len() + endnotes.len(), source_notes, "{name}");
        let mut positions = notes
            .iter()
            .chain(endnotes.iter())
            .map(|note| note.reference_position)
            .collect::<Vec<_>>();
        positions.sort_unstable();
        assert!(positions.windows(2).all(|pair| pair[0] < pair[1]), "{name}");
        let back = convert(&doc.output, FileFormat::Docx, &Options::new()).unwrap();
        let reopened = litchi_docx::Package::from_bytes(&back.output).unwrap();
        let (back_model, _) = litchi_docx::compose::read(&reopened).unwrap();
        assert_eq!(
            back_model.footnotes.len() + back_model.endnotes.len(),
            source_notes,
            "{name}"
        );
    }

    let bytes = std::fs::read(root.join("../../test-data/ooxml/docx/headerFooter.docx")).unwrap();
    let doc = convert(&bytes, FileFormat::Doc, &Options::new()).unwrap();
    let package = litchi_doc::Package::from_bytes(&doc.output).unwrap();
    let document = package.document();
    assert!(
        document
            .headers()
            .unwrap()
            .iter()
            .any(|header| !header.text().is_empty())
    );
    assert!(
        document
            .footers()
            .unwrap()
            .iter()
            .any(|footer| !footer.text().is_empty())
    );
    let back = convert(&doc.output, FileFormat::Docx, &Options::new()).unwrap();
    let reopened = litchi_docx::Package::from_bytes(&back.output).unwrap();
    let (model, _) = litchi_docx::compose::read(&reopened).unwrap();
    assert!(
        model.sections.iter().any(|section| {
            section.headers.default.is_some() || section.footers.default.is_some()
        })
    );
}

#[test]
fn header_picture_survives_docx_docx_round_trip() {
    let root = std::path::Path::new(env!("CARGO_MANIFEST_DIR"));
    let bytes = std::fs::read(root.join("../../test-data/ooxml/docx/headerPic.docx")).unwrap();
    let source = litchi_docx::Package::from_bytes(&bytes).unwrap();
    let (model, _) = litchi_docx::compose::read(&source).unwrap();
    let source_pictures = model
        .sections
        .iter()
        .flat_map(|section| [&section.headers, &section.footers])
        .flat_map(|set| [&set.default, &set.first, &set.even])
        .flatten()
        .flat_map(|blocks| blocks.iter())
        .filter_map(|block| match block {
            litchi_docx::compose::Block::Paragraph(paragraph) => Some(paragraph),
            litchi_docx::compose::Block::Table(_) => None,
        })
        .flat_map(|paragraph| paragraph.inlines.iter())
        .filter(|inline| matches!(inline, litchi_docx::compose::Inline::Picture(_)))
        .count();
    assert!(source_pictures > 0);

    let doc = convert(&bytes, FileFormat::Doc, &Options::new()).unwrap();
    let package = litchi_doc::Package::from_bytes(&doc.output).unwrap();
    let document = package.document();
    let mut target_pictures = 0;
    for story in document
        .headers()
        .unwrap()
        .into_iter()
        .chain(document.footers().unwrap())
    {
        for paragraph in story.paragraphs().unwrap() {
            for run in paragraph.runs().unwrap() {
                if let Some(image) = run.image() {
                    assert!(
                        !document
                            .image_data(image)
                            .unwrap()
                            .data()
                            .unwrap()
                            .is_empty()
                    );
                    target_pictures += 1;
                }
            }
        }
    }
    assert_eq!(target_pictures, source_pictures);

    let back = convert(&doc.output, FileFormat::Docx, &Options::new()).unwrap();
    let reopened = litchi_docx::Package::from_bytes(&back.output).unwrap();
    let (back_model, _) = litchi_docx::compose::read(&reopened).unwrap();
    let back_pictures = back_model
        .sections
        .iter()
        .flat_map(|section| [&section.headers, &section.footers])
        .flat_map(|set| [&set.default, &set.first, &set.even])
        .flatten()
        .flat_map(|blocks| blocks.iter())
        .filter_map(|block| match block {
            litchi_docx::compose::Block::Paragraph(paragraph) => Some(paragraph),
            litchi_docx::compose::Block::Table(_) => None,
        })
        .flat_map(|paragraph| paragraph.inlines.iter())
        .filter(|inline| matches!(inline, litchi_docx::compose::Inline::Picture(_)))
        .count();
    assert_eq!(back_pictures, source_pictures);
}

/// A field in a DOC text box shows its result, never its instruction.
#[test]
fn doc_text_box_fields_show_their_results_not_their_instructions() {
    use litchi_doc::builder::Builder;
    use litchi_doc::writer::{FloatingPosition, Kind as DrawingKind, Shape as DrawingShape};

    let mut writer = Builder::new();
    writer.add_paragraph("before the box").unwrap();
    writer
        .insert_floating_text_box(
            DrawingShape::new(DrawingKind::Rectangle, 3600, 1800).unwrap(),
            FloatingPosition::new(2500, 1200),
            "Mail \u{13} HYPERLINK \"mailto:a@example.com\" \u{14}a@example.com\u{15}\n\
             \u{13} EMBED Word.Picture.8 \u{14}\u{1}\u{15}Figure",
        )
        .unwrap();
    let mut bytes = std::io::Cursor::new(Vec::new());
    writer.build().unwrap().write_to(&mut bytes).unwrap();

    let converted = convert(&bytes.into_inner(), FileFormat::Docx, &Options::new()).unwrap();
    let package = litchi_docx::Package::from_bytes(&converted.output).unwrap();
    let text = package.document().unwrap().text().unwrap();
    assert!(text.contains("Mail a@example.com"), "{text:?}");
    assert!(text.contains("Figure"), "{text:?}");
    assert!(!text.contains("HYPERLINK"), "{text:?}");
    assert!(!text.contains("EMBED"), "{text:?}");
    let findings = converted.report.findings();
    for category in [Category::EmbeddedObjects, Category::Fields] {
        assert!(
            findings.iter().any(|finding| finding.category == category),
            "{category:?}: {findings:?}"
        );
    }
}

/// A DOC text box carries its text into the DOCX body at its anchor, as a
/// flattened text box, instead of being dropped.
#[test]
fn doc_text_boxes_carry_their_text_into_docx() {
    use litchi_doc::builder::Builder;
    use litchi_doc::writer::{FloatingPosition, Kind as DrawingKind, Shape as DrawingShape};

    let mut writer = Builder::new();
    writer.add_paragraph("before the box").unwrap();
    writer
        .insert_floating_text_box(
            DrawingShape::new(DrawingKind::Rectangle, 3600, 1800).unwrap(),
            FloatingPosition::new(2500, 1200),
            "Boxed words\nsecond line",
        )
        .unwrap();
    writer.add_paragraph("after the box").unwrap();
    let mut bytes = std::io::Cursor::new(Vec::new());
    writer.build().unwrap().write_to(&mut bytes).unwrap();

    let converted = convert(&bytes.into_inner(), FileFormat::Docx, &Options::new()).unwrap();
    let findings = converted.report.findings();
    assert!(
        findings
            .iter()
            .all(|finding| finding.severity != litchi_convert::Severity::Dropped),
        "{findings:?}"
    );
    assert!(
        findings
            .iter()
            .any(|finding| finding.category == Category::Shapes),
        "{findings:?}"
    );
    let package = litchi_docx::Package::from_bytes(&converted.output).unwrap();
    let text = package.document().unwrap().text().unwrap();
    assert!(text.contains("Boxed words"), "{text:?}");
    assert!(text.contains("second line"), "{text:?}");
    assert!(text.contains("after the box"), "{text:?}");
}

/// A numbered paragraph style with a direct skip in the body and in a cell.
fn doc_with_skipped_list_items() -> Vec<u8> {
    use litchi_doc::sprm_operations::{SPRM_P_ILFO, SPRM_P_ILVL};
    use litchi_doc::writer::{
        ListFormatOverride, ListLevel, ListStructure, NumberFormat, stylesheet::StyleDefinition,
    };
    use litchi_doc::{Builder, CharacterFormatting, ParagraphFormatting, StyleKind};

    let mut builder = Builder::new();
    let mut list = ListStructure::new(7);
    list.add_level(ListLevel::new(1, NumberFormat::Arabic));
    builder.add_list(list);
    builder.add_list_override(ListFormatOverride::new(7, 1));
    let style_pap = [
        &15u16.to_le_bytes()[..],
        &SPRM_P_ILVL.to_le_bytes(),
        &[0],
        &SPRM_P_ILFO.to_le_bytes(),
        &1u16.to_le_bytes(),
    ]
    .concat();
    let style = builder
        .add_style(
            StyleDefinition::new(StyleKind::Paragraph, "Steps")
                .with_property_sets(vec![style_pap, Vec::new()]),
        )
        .unwrap();
    let numbered = ParagraphFormatting {
        style_index: Some(style),
        ..Default::default()
    };
    let skip = ParagraphFormatting {
        ilfo: Some(1),
        ilvl: Some(12),
        ..numbered.clone()
    };
    builder
        .add_formatted_paragraph("Before", numbered.clone())
        .unwrap();
    builder
        .add_formatted_paragraph("Body", skip.clone())
        .unwrap();
    let table = builder.add_table_in_flow(1, 1).unwrap();
    builder
        .set_table_cell_paragraph_runs(
            table,
            0,
            0,
            vec![("Cell".to_owned(), CharacterFormatting::default())],
            skip,
        )
        .unwrap();
    builder
        .add_formatted_paragraph("After", numbered.clone())
        .unwrap();
    builder
        .add_formatted_paragraph(
            "Already cancelled",
            ParagraphFormatting {
                ilfo: Some(0),
                ilvl: Some(12),
                ..numbered
            },
        )
        .unwrap();
    builder.build().unwrap().to_bytes().unwrap()
}

/// Patch only the indicated sprmPIlvl operands of the synthetic DOC.
fn replace_doc_list_level(
    bytes: &[u8],
    stream: &str,
    from: u8,
    to: u8,
    expected: usize,
) -> Vec<u8> {
    use litchi_cfb::{SameLengthStreamSplice, SharedOleFile};
    use litchi_doc::sprm_operations::{SPRM_P_ILFO, SPRM_P_ILVL};
    use std::sync::Arc;
    if from == to {
        return bytes.to_vec();
    }
    let source = Arc::new(litchi_core::OwnedSource::new(bytes.to_vec()));
    let ole = SharedOleFile::open(source, Default::default()).unwrap();
    let fields = ole.open_stream(&[stream]).unwrap();
    let binding = [
        SPRM_P_ILVL.to_le_bytes().as_slice(),
        &[from],
        &SPRM_P_ILFO.to_le_bytes(),
        &1u16.to_le_bytes(),
    ]
    .concat();
    let splices: Vec<_> = fields
        .windows(binding.len())
        .enumerate()
        .filter(|(_, field)| *field == binding)
        .map(|(offset, _)| {
            SameLengthStreamSplice::new(
                vec![stream.to_owned()],
                (offset + 2) as u64,
                Arc::from([from]),
                Arc::from([to]),
            )
        })
        .collect();
    assert_eq!(splices.len(), expected);
    let mut output = Vec::new();
    ole.plan_same_length_stream_splices(splices, Default::default())
        .unwrap()
        .write_to(&mut output)
        .unwrap();
    output
}

#[test]
fn doc_body_levels_cancel_inherited_docx_numbering_in_paragraphs_and_cells() {
    use litchi_convert::{Finding, Location, Reason, Story};
    let bytes = doc_with_skipped_list_items();
    for level in 9..=12u8 {
        let input = replace_doc_list_level(&bytes, "WordDocument", 12, level, 2);
        let converted = convert(&input, FileFormat::Docx, &Options::new()).unwrap();
        let doc = litchi_docx::Package::from_bytes(&converted.output)
            .unwrap()
            .document()
            .unwrap();
        assert_eq!(
            doc.styles()
                .unwrap()
                .resolved_numbering("Steps")
                .unwrap()
                .unwrap()
                .num_id,
            1
        );
        let paragraphs = doc.paragraphs().unwrap();
        let paragraph = |text| {
            paragraphs
                .iter()
                .find(|p| p.text().unwrap() == text)
                .unwrap()
        };
        let body = paragraph("Body");
        assert_eq!(
            paragraph("Already cancelled").numbering().unwrap(),
            Some(litchi_docx::numbering::Paragraph {
                num_id: 0,
                level: 8
            })
        );
        let cell = doc.tables().unwrap()[0].cell(0, 0).unwrap().unwrap();
        for paragraph in [body, &cell.paragraphs().unwrap()[0]] {
            assert_eq!(paragraph.style_id().unwrap().as_deref(), Some("Steps"));
            assert_eq!(
                paragraph.numbering().unwrap(),
                Some(litchi_docx::numbering::Paragraph {
                    num_id: 0,
                    level: 0
                })
            );
        }
        assert_eq!(
            doc.resolved_list_items()
                .unwrap()
                .iter()
                .map(|p| (p.text.as_str(), p.value))
                .collect::<Vec<_>>(),
            [("Before", 1), ("After", 2)]
        );
        let findings: Vec<_> = converted
            .report
            .findings_in(Category::Numbering)
            .cloned()
            .collect();
        let expected: Vec<_> = if level == 12 {
            Vec::new()
        } else {
            [1, 2]
                .map(|index| {
                    Finding::degraded(
                        Category::Numbering,
                        Location::Paragraph {
                            story: Story::Main,
                            index,
                        },
                        Reason::ProducerOptionalValueIgnored {
                            field: "sprmPIlvl",
                            value: u32::from(level),
                        },
                    )
                })
                .to_vec()
        };
        assert_eq!(findings, expected);
    }
}

#[test]
fn a_reserved_style_level_is_reported_on_the_style_once() {
    use litchi_convert::{Finding, Location, Reason};

    let bytes = doc_with_skipped_list_items();
    let package = litchi_doc::Package::from_bytes(&bytes).unwrap();
    let table = if package.document().fib().which_table_stream() {
        "1Table"
    } else {
        "0Table"
    };
    let input = replace_doc_list_level(&bytes, table, 0, 10, 1);
    let converted = convert(&input, FileFormat::Docx, &Options::new()).unwrap();
    let document = litchi_docx::Package::from_bytes(&converted.output)
        .unwrap()
        .document()
        .unwrap();
    assert_eq!(
        document
            .styles()
            .unwrap()
            .resolved_numbering("Steps")
            .unwrap(),
        Some(litchi_docx::numbering::Paragraph {
            num_id: 0,
            level: 0
        })
    );
    assert!(document.resolved_list_items().unwrap().is_empty());
    let finding = Finding::degraded(
        Category::Numbering,
        Location::Document,
        Reason::ProducerOptionalValueIgnored {
            field: "sprmPIlvl",
            value: 10,
        },
    );
    assert_eq!(
        converted
            .report
            .findings_in(Category::Numbering)
            .collect::<Vec<_>>(),
        [&finding]
    );
    assert!(
        matches!(convert(&input, FileFormat::Docx, &Options::new().on_loss(OnLoss::Fail)),
        Err(Error::LossRefused { finding: refused }) if *refused == finding)
    );
}

#[test]
fn a_doc_list_start_value_out_of_range_is_reported_for_docx() {
    use litchi_doc::writer::numbering::{ListFormatOverride, ListLevel, ListStructure};
    let mut builder = litchi_doc::Builder::new();
    let mut list = ListStructure::new(7);
    let mut level = ListLevel::new(5, litchi_doc::parts::numbering::NumberFormat::Decimal);
    level.number_text = "%1.".to_owned();
    list.add_level(level);
    builder.add_list(list);
    builder.add_list_override(ListFormatOverride::new(7, 1));
    builder
        .add_paragraph_runs(
            vec![(
                "item".to_owned(),
                litchi_doc::CharacterFormatting::default(),
            )],
            litchi_doc::ParagraphFormatting {
                ilvl: Some(0),
                ilfo: Some(1),
                ..litchi_doc::ParagraphFormatting::default()
            },
        )
        .unwrap();
    let mut bytes = std::io::Cursor::new(Vec::new());
    builder.build().unwrap().write_to(&mut bytes).unwrap();
    let bytes = bytes.into_inner();
    let clean = convert(&bytes, FileFormat::Docx, &Options::new()).unwrap();
    assert!(
        clean
            .report
            .findings_in(Category::Numbering)
            .next()
            .is_none()
    );

    // Store a start value of 0x8000 in the list's only level, right after
    // the one 28-byte LSTF.
    let mut ole = litchi_cfb::OleFile::open(
        std::io::Cursor::new(bytes.as_slice()),
        litchi_cfb::OleFileLimits::default(),
    )
    .unwrap();
    let word_document = ole.open_stream(&["WordDocument"]).unwrap();
    let fib = litchi_doc::parts::fib::FileInformationBlock::parse(&word_document).unwrap();
    let (fc, _) = fib.get_table_pointer(73).unwrap();
    let mut writer = litchi_cfb::writer::OleWriter::new();
    for path in ole.list_streams() {
        let names: Vec<&str> = path.iter().map(String::as_str).collect();
        let mut data = ole.open_stream(&names).unwrap();
        if names == ["1Table"] || names == ["0Table"] {
            let lvl = fc as usize + 2 + 28;
            data[lvl..lvl + 4].copy_from_slice(&0x8000u32.to_le_bytes());
        }
        for depth in 1..names.len() {
            writer.create_storage(&names[..depth]).unwrap();
        }
        writer.create_stream(&names, &data).unwrap();
    }
    let mut patched = std::io::Cursor::new(Vec::new());
    writer.write_to(&mut patched).unwrap();
    let converted = convert(&patched.into_inner(), FileFormat::Docx, &Options::new()).unwrap();
    assert!(
        converted
            .report
            .findings_in(Category::Numbering)
            .next()
            .is_some(),
        "{:?}",
        converted.report.findings()
    );
}

#[test]
fn comment_attachments_stay_in_the_main_story() {
    use litchi_convert::{Location, Reason, Story};
    use litchi_core::Position;
    use litchi_doc::writer::{CommentEntry, FootnoteEntry};
    use litchi_docx::compose::{Block, Inline, Paragraph};

    fn paragraph_named<'a>(blocks: &'a [Block], name: &str) -> Option<&'a Paragraph> {
        blocks.iter().find_map(|block| match block {
            Block::Paragraph(p) => {
                let text: String = p
                    .inlines
                    .iter()
                    .filter_map(|inline| match inline {
                        Inline::Text { text, .. } => Some(text.as_str()),
                        _ => None,
                    })
                    .collect();
                (text == name).then_some(p)
            },
            Block::Table(t) => t
                .rows
                .iter()
                .flat_map(|row| &row.cells)
                .find_map(|cell| paragraph_named(&cell.blocks, name)),
        })
    }

    for ranged in [false, true] {
        let mut writer = litchi_doc::Builder::new();
        writer.add_paragraph("First").unwrap();
        let table = writer.add_table_in_flow(1, 1).unwrap();
        writer.set_table_cell_text(table, 0, 0, "Cell").unwrap();
        writer.add_paragraph("Last").unwrap();
        writer.set_odd_header("Header");
        writer.add_footnote(FootnoteEntry::new(0, "Footnote", 1));
        let comment = CommentEntry::new(3, "Keep review", "Alice", "A");
        writer.add_comment(if ranged {
            comment.with_range(0, 1)
        } else {
            comment
        });
        let mut buffer = std::io::Cursor::new(Vec::new());
        writer.build().unwrap().write_to(&mut buffer).unwrap();
        let bytes = buffer.into_inner();
        let source = litchi_doc::Package::from_bytes(&bytes).unwrap().document();
        let fib = source.fib();
        let main_end = fib.get_main_doc_range().1;
        let header = source
            .header_footer_slot(
                Position::new(0),
                litchi_doc::parts::headers::HeaderFooterType::OddPageHeader,
            )
            .unwrap()
            .cp_range()
            .unwrap()
            .start();
        let footnote = fib.get_footnote_range().unwrap().0;
        let cell = source
            .body_blocks()
            .unwrap()
            .get_kind(litchi_doc::StoryBlockKind::Table, Position::new(0))
            .unwrap()
            .cp_range()
            .start();

        // Edits to the reference, range-start and range-end PLCs, respectively.
        let cases = if ranged {
            vec![
                (vec![(42, footnote), (43, header)], "Last", false, true),
                (vec![(42, cell), (43, header)], "Cell", false, true),
                (vec![(4, header)], "First", true, true),
                (vec![(43, main_end)], "Last", true, false),
            ]
        } else {
            vec![
                (vec![(4, footnote)], "Last", false, true),
                (vec![(4, header)], "Last", false, true),
                (vec![(4, u32::MAX)], "Last", false, true),
            ]
        };
        for (changes, target, keep_range, relocated) in cases {
            let mut edit = litchi_ole_common::object::Package::open(bytes.clone())
                .unwrap()
                .edit()
                .unwrap();
            let path = [if fib.which_table_stream() {
                "1Table"
            } else {
                "0Table"
            }
            .to_owned()];
            let mut table = edit.stream(&path).unwrap().to_vec();
            for (index, cp) in changes {
                let offset = fib.get_table_pointer(index).unwrap().0 as usize;
                table[offset..offset + 4].copy_from_slice(&cp.to_le_bytes());
            }
            edit.put_stream(&path, table).unwrap();
            let mut input = Vec::new();
            edit.commit()
                .unwrap()
                .into_package()
                .write_to(&mut input)
                .unwrap();

            let converted = convert(&input, FileFormat::Docx, &Options::new()).unwrap();
            let findings: Vec<_> = converted.report.findings_in(Category::Comments).collect();
            assert_eq!(findings.len(), usize::from(relocated));
            if relocated {
                assert_eq!(
                    findings[0].location,
                    Location::Note {
                        story: Story::Comment,
                        index: 0
                    }
                );
                assert_eq!(findings[0].reason, Reason::Approximated);
            }
            let package = litchi_docx::Package::from_bytes(&converted.output).unwrap();
            let xml = |path| {
                String::from_utf8(package.part_xml(path).unwrap().unwrap().to_vec()).unwrap()
            };
            let main = xml("/word/document.xml");
            assert_eq!(main.matches("w:commentReference").count(), 1);
            for marker in ["w:commentRangeStart", "w:commentRangeEnd"] {
                assert_eq!(main.matches(marker).count(), usize::from(keep_range));
            }
            for (part, text) in [
                ("/word/header1.xml", "Header"),
                ("/word/footnotes.xml", "Footnote"),
                ("/word/comments.xml", "Keep review"),
            ] {
                let story = xml(part);
                assert!(story.contains(text), "{part}");
                for marker in [
                    "w:commentRangeStart",
                    "w:commentRangeEnd",
                    "w:commentReference",
                ] {
                    assert!(!story.contains(marker), "{marker} in {part}");
                }
            }
            let (doc, _) = litchi_docx::compose::read(&package).unwrap();
            let last = paragraph_named(&doc.body, target).unwrap().inlines.last();
            if relocated {
                assert!(
                    matches!(last, Some(Inline::CommentReference { index: 0, .. })),
                    "{target}"
                );
            } else {
                assert!(
                    matches!(last, Some(Inline::CommentEnd { index: 0 })),
                    "{target}"
                );
            }
        }
    }
}

#[test]
fn unresolved_legacy_sizes_preserve_the_last_absolute_size_and_report_loss() {
    use litchi_convert::Reason;
    let mut builder = litchi_doc::Builder::new();
    let format = litchi_doc::writer::CharacterFormatting {
        bold: Some(true),
        italic: Some(true),
        font_size: Some(32),
        ..Default::default()
    };
    builder
        .add_paragraph_runs(vec![("text".into(), format)], Default::default())
        .unwrap();
    let original = builder.build().unwrap().to_bytes().unwrap();
    // Shorten the sole formatted run's CHPX in place, leaving its FKP offset intact.
    let marker = [10, 0x35, 8, 1, 0x36, 8, 1, 0x43, 0x4a, 32, 0];
    let offset = original
        .windows(marker.len())
        .position(|b| b == marker)
        .unwrap();
    for modifier in [
        &[0x44, 0x2a, 0xff][..],
        &[0x44, 0x2a, 1],
        &[0x4d, 0x4a, 100, 0],
        &[0x4d, 0x4a, 0xff, 0xff],
    ] {
        for overridden in [false, true] {
            let size = [0x43, 0x4a, 32, 0];
            let group = if overridden {
                [modifier, &size].concat()
            } else {
                [&size[..], modifier].concat()
            };
            let mut bytes = original.clone();
            bytes[offset] = group.len() as u8;
            bytes[offset + 1..][..group.len()].copy_from_slice(&group);
            let result = convert(&bytes, FileFormat::Docx, &Options::new()).unwrap();
            let loss = |f: &litchi_convert::Finding| {
                f.category == Category::CharacterFormatting && f.reason == Reason::NotRepresentable
            };
            assert_eq!(
                result.report.findings().iter().any(loss),
                !overridden,
                "{modifier:?}"
            );
            let docx = litchi_docx::Package::from_bytes(&result.output).unwrap();
            let doc = docx.document().unwrap();
            let xml = String::from_utf8_lossy(doc.part().xml_bytes());
            assert!(xml.contains(r#"<w:sz w:val="32""#), "{xml}");
            let strict = Options::new().on_loss(OnLoss::Fail);
            let outcome = convert(&bytes, FileFormat::Docx, &strict);
            if overridden {
                outcome.unwrap();
            } else {
                assert!(matches!(outcome, Err(Error::LossRefused { finding }) if loss(&finding)));
            }
        }
    }
}

#[test]
fn a_style_size_adjustment_survives_until_an_absolute_override() {
    use litchi_convert::{Location, Reason, Story};

    let mut bytes = include_bytes!("../../../test-data/ole/doc/HeaderFooterUnicode.doc").to_vec();
    // Normal sets 16 pt followed by a legacy size multiplier. Only the
    // first paragraph has a later absolute override, at 19 pt.
    assert_eq!(bytes[11422..11424], [24, 0]);
    bytes[11424..11448].copy_from_slice(&[
        0x33, 0x2a, 0, 0x35, 8, 0x81, 0x43, 0x4a, 32, 0, 0x4d, 0x4a, 100, 0, 0x6d, 0x48, 9, 4,
        0x36, 8, 0, 0x36, 8, 0,
    ]);
    let page = &mut bytes[3584..4096];
    assert_eq!(page[511], 33);
    let position = usize::from(page[136]) * 2;
    let mut group = page[position + 1..position + 7].to_vec();
    group.extend([0x35, 8, 1, 0x43, 0x4a, 38, 0]);
    page[136] = 85;
    page[170] = group.len() as u8;
    page[171..][..group.len()].copy_from_slice(&group);
    let output = convert(&bytes, FileFormat::Docx, &Options::new()).unwrap();
    let docx = litchi_docx::Package::from_bytes(&output.output).unwrap();
    let styles = docx.part_xml("/word/styles.xml").unwrap().unwrap();
    let xml = String::from_utf8_lossy(&styles);
    assert!(xml.contains(r#"<w:sz w:val="32""#));
    assert!(!xml.contains(r#"<w:sz w:val="64""#));
    let refusal = convert(
        &bytes,
        FileFormat::Docx,
        &Options::new().on_loss(OnLoss::Fail),
    );
    assert!(
        matches!(refusal,Err(Error::LossRefused{finding}) if finding.category==Category::CharacterFormatting
        && finding.reason==Reason::NotRepresentable && finding.location==Location::Paragraph{story:Story::Main,index:1})
    );
}

#[test]
fn export_only_splits_inline_text_for_a_real_format_difference() {
    // The two spans share an RSID whose bytes include 0x44, the low byte
    // of sprmCHpsInc. It must never be interpreted as a size operand.
    let split = |codes: [u8; 2]| {
        let mut bytes =
            include_bytes!("../../../test-data/ole/doc/HeaderFooterUnicode.doc").to_vec();
        let page = &mut bytes[3584..4096];
        assert_eq!(page[511], 33);
        let start = u32::from_le_bytes(page[0..4].try_into().unwrap());
        page.copy_within(136..169, 141);
        page.copy_within(4..136, 8);
        page[4..8].copy_from_slice(&(start + 4).to_le_bytes());
        page[511] = 34;
        for (i, code) in codes.into_iter().enumerate() {
            let offset = 180 + i * 24;
            page[140 + i] = (offset / 2) as u8;
            page[offset..offset + 10]
                .copy_from_slice(&[9, 0x16, 0x68, 0x44, 0x27, 0x21, 0, 0x3e, 0x2a, code]);
        }
        bytes
    };
    for (codes, runs) in [([1, 1], 1), ([10, 11], 2)] {
        let bytes = split(codes);
        let source = litchi_doc::Package::from_bytes(&bytes).unwrap().document();
        let paragraphs = source.paragraphs().unwrap();
        let paragraph = &paragraphs[0];
        // Distinct Kul values already separate the native runs. Export
        // needs no additional fragments to recover the two patterns.
        assert_eq!(paragraph.iter_runs().len(), runs);
        for run in paragraph.iter_runs() {
            let parts = source
                .conversion_spans(run, paragraph.properties().style_index, false)
                .unwrap();
            assert!(parts.is_empty());
        }
        let result = convert(&bytes, FileFormat::Docx, &Options::new()).unwrap();
        let docx = litchi_docx::Package::from_bytes(&result.output).unwrap();
        let xml = docx.part_xml("/word/document.xml").unwrap().unwrap();
        let text = String::from_utf8_lossy(&xml);
        if runs == 1 {
            assert!(text.contains("<w:t>This is a fairly simple"));
        } else {
            assert!(text.contains(r#"<w:u w:val="dotDotDash"/></w:rPr><w:t>Th</w:t>"#));
            assert!(text.contains(r#"<w:u w:val="wave"/></w:rPr><w:t>is is a fairly simple"#));
        }
    }
}

#[test]
fn reserved_custom_names_cannot_overwrite_the_binary_hyperlink_base() {
    use litchi_docx::compose::{self, Block, Inline, Paragraph};
    use litchi_ole_common::property_set::{Value, user_defined};
    use litchi_ooxml_common::custom;

    for base in [None, Some("https://example.invalid/base/")] {
        for name in [
            "_PID_LINKBASE",
            "_pid_linkbase",
            "_PID_HLINKS",
            "_PID_GUID",
            "_MarkAsFinal",
            "Solution URL",
            "_SharedFileIndex1",
            "_AssemblyFile10",
            "_EmailEntryID0",
            "_PreviousAdHocReviewCycleID",
        ] {
            let mut model = compose::Document::default();
            model.metadata.hyperlink_base = base.map(str::to_owned);
            model.body.push(Block::Paragraph(Paragraph {
                inlines: vec![Inline::Text {
                    text: "Document".into(),
                    props: Default::default(),
                }],
                ..Default::default()
            }));
            let mut props = custom::Props::new();
            props
                .insert(name, custom::Value::Text("custom value".into()))
                .unwrap();
            props
                .insert("_PID_GUID_", custom::Value::Text("ordinary".into()))
                .unwrap();
            model.custom_props = Some(props);
            let source = compose::write(&model).unwrap().package.to_bytes().unwrap();
            let strict = Options::new().on_loss(OnLoss::Fail);
            assert!(
                matches!(convert(&source, FileFormat::Doc, &strict),
                Err(Error::LossRefused {finding}) if finding.category==Category::Metadata),
                "{name}"
            );
            let output = convert(&source, FileFormat::Doc, &Options::new()).unwrap();
            assert!(
                output
                    .report
                    .findings()
                    .iter()
                    .any(|f| f.category == Category::Metadata)
            );
            let doc = litchi_doc::Package::from_bytes(&output.output).unwrap();
            let section = doc
                .property_sets()
                .unwrap()
                .user_defined_properties()
                .unwrap()
                .unwrap();
            assert!(
                section
                    .named_properties()
                    .any(|(key, _)| key == "_PID_GUID_")
            );
            assert!(
                section
                    .named_properties()
                    .all(|(key, value)| !key.eq_ignore_ascii_case(name)
                        || (key == user_defined::LINK_BASE && matches!(value, Value::Blob(_))))
            );
            let stored = user_defined::Properties::new(&section, Default::default())
                .unwrap()
                .link_base()
                .unwrap();
            assert_eq!(stored.as_ref().map(|v| v.value()), base, "{name}");
        }
    }
}

#[test]
fn resetting_an_explicit_underline_reports_the_conflict_with_inherited_formatting() {
    use litchi_doc::writer::stylesheet::StyleDefinition;
    use litchi_doc::{Builder, CharacterFormatting, ParagraphFormatting, StyleKind};
    let mut builder = Builder::new();
    let style = StyleDefinition::new(StyleKind::Paragraph, "Wave").with_property_sets(vec![
        15u16.to_le_bytes().to_vec(),
        vec![0x3e, 0x2a, 11, 0x77, 0x68, 0x5d, 0xaa, 0x44, 0],
    ]);
    let style_index = Some(builder.add_style(style).unwrap());
    let format = CharacterFormatting {
        bold: Some(true),
        italic: Some(true),
        ..Default::default()
    };
    builder
        .add_paragraph_runs(
            vec![("text".into(), format)],
            ParagraphFormatting {
                style_index,
                ..Default::default()
            },
        )
        .unwrap();
    let mut bytes = builder.build().unwrap().to_bytes().unwrap();
    let marker = [6, 0x35, 8, 1, 0x36, 8, 1];
    let at = bytes
        .windows(marker.len())
        .position(|b| b == marker)
        .unwrap()
        + 1;
    for reset in [0x32, 0x33] {
        bytes[at..at + 6].copy_from_slice(&[0x3e, 0x2a, 0, reset, 0x2a, 0]);
        let outcome = convert(&bytes, FileFormat::Docx, &Options::new()).unwrap();
        assert!(
            outcome
                .report
                .findings()
                .iter()
                .any(|f| f.category == Category::CharacterFormatting)
        );
        let package = litchi_docx::Package::from_bytes(&outcome.output).unwrap();
        let xml = package.part_xml("/word/document.xml").unwrap().unwrap();
        assert!(String::from_utf8_lossy(&xml).contains(r#"<w:u w:val="none""#));
        let strict = Options::new().on_loss(OnLoss::Fail);
        assert!(matches!(convert(&bytes,FileFormat::Docx,&strict),
            Err(Error::LossRefused{finding}) if finding.category==Category::CharacterFormatting));
    }
}

#[test]
fn underline_before_a_character_style_is_ambiguous_even_after_a_reset() {
    use litchi_doc::writer::stylesheet::StyleDefinition;
    use litchi_doc::{Builder, CharacterFormatting, ParagraphFormatting, StyleKind};
    let mut builder = Builder::new();
    // Character style 15 does not supply an underline. The paragraph
    // style has a wave, while Writer keeps the direct thick line.
    builder
        .add_style(StyleDefinition::new(StyleKind::Character, "Emphasis"))
        .unwrap();
    let style_index = Some(
        builder
            .add_style(
                StyleDefinition::new(StyleKind::Paragraph, "Wave")
                    .with_property_sets(vec![16u16.to_le_bytes().to_vec(), vec![0x3e, 0x2a, 11]]),
            )
            .unwrap(),
    );
    let format = CharacterFormatting {
        bold: Some(true),
        italic: Some(true),
        font_size: Some(32),
        ..Default::default()
    };
    builder
        .add_paragraph_runs(
            vec![("Check these marked words.".into(), format)],
            ParagraphFormatting {
                style_index,
                ..Default::default()
            },
        )
        .unwrap();
    let mut bytes = builder.build().unwrap().to_bytes().unwrap();
    let marker = [10, 0x35, 8, 1, 0x36, 8, 1, 0x43, 0x4a, 32, 0];
    let at = bytes
        .windows(marker.len())
        .position(|w| w == marker)
        .unwrap();
    for prefix in [&[0x33, 0x2a, 0][..], &[0x32, 0x2a, 0], &[]] {
        let group = [prefix, &[0x3e, 0x2a, 6, 0x30, 0x4a, 15, 0]].concat();
        bytes[at] = group.len() as u8;
        bytes[at + 1..][..group.len()].copy_from_slice(&group);
        let strict = Options::new().on_loss(OnLoss::Fail);
        assert!(
            matches!(convert(&bytes,FileFormat::Docx,&strict),Err(Error::LossRefused{finding}) if finding.category==Category::CharacterFormatting)
        );
        let ordinary = convert(&bytes, FileFormat::Docx, &Options::new()).unwrap();
        assert!(
            ordinary
                .report
                .findings()
                .iter()
                .any(|f| f.category == Category::CharacterFormatting)
        );
        let package = litchi_docx::Package::from_bytes(&ordinary.output).unwrap();
        assert_eq!(
            package.document().unwrap().paragraphs().unwrap()[0]
                .text()
                .unwrap(),
            "Check these marked words."
        );
    }
}

#[test]
fn doc_section_flow_survives_and_omitted_borders_refuse_strict_publication() {
    use litchi_convert::{Location, Reason, convert_file};
    use litchi_doc::{Border, Borders, Color, Style, TextFlow};
    use litchi_docx::compose::CellTextDirection as Flow;

    for (flow, expected) in [
        (TextFlow::TopToBottomAsian, Flow::TopToBottomRightToLeft),
        (TextFlow::BottomToTop, Flow::BottomToTopLeftToRight),
    ] {
        let mut builder = litchi_doc::Builder::new();
        builder.add_paragraph("Direction").unwrap();
        builder.set_section_text_flow(flow);
        builder
            .set_section_page_borders(Borders {
                top: Some(Border {
                    style: Style::Single,
                    width_eighth_points: 8,
                    color: Color::Red,
                    spacing_points: 4,
                    shadow: false,
                    frame: false,
                }),
                ..Borders::default()
            })
            .unwrap();
        let input = builder.build().unwrap().to_bytes().unwrap();
        let doc = litchi_doc::Package::from_bytes(&input).unwrap().document();
        assert_eq!(doc.sections()[0].text_flow, flow);
        assert!(doc.sections()[0].page_borders.top.is_some());
        let result = convert(&input, FileFormat::Docx, &Options::new()).unwrap();
        let output = litchi_docx::Package::from_bytes(&result.output).unwrap();
        let (model, _) = litchi_docx::compose::read(&output).unwrap();
        assert_eq!(model.sections[0].props.text_direction, Some(expected));
        let loss = result.report.findings_in(Category::Sections).find(|f|
            matches!(&f.reason, Reason::UnmappedSourceItem {name} if name=="SEPX.pageBorders")
        ).unwrap();
        assert_eq!(loss.location, Location::Section { index: 0 });
        let dir = tempfile::tempdir().unwrap();
        let src = dir.path().join("flow.doc");
        let dest = dir.path().join("flow.docx");
        std::fs::write(&src, input).unwrap();
        assert!(
            matches!(convert_file(src, &dest, &Options::new().on_loss(OnLoss::Fail)),
            Err(Error::LossRefused{finding}) if *finding == *loss)
        );
        assert!(!dest.exists());
    }
}

#[test]
fn omitted_doc_layout_properties_identify_their_source_while_text_survives() {
    use litchi_convert::{Location, Reason};
    for (path, category, property) in [
        (
            "govdocs1/doc/168065.doc",
            Category::PrintSettings,
            "SEPX.paperSourceAndKind",
        ),
        (
            "govdocs1/doc/102760.doc",
            Category::FootnotesEndnotes,
            "SEPX.noteSettings",
        ),
        (
            "ole/doc/3endnotes.doc",
            Category::Sections,
            "SEPX.characterPitchAdjustment",
        ),
        (
            "govdocs1/doc/065707.doc",
            Category::ParagraphFormatting,
            "PAP.frame",
        ),
        (
            "poi/test-data/document/test.doc",
            Category::ParagraphFormatting,
            "PAP.dropCap",
        ),
    ] {
        let input = std::fs::read(
            std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
                .join("../../test-data")
                .join(path),
        )
        .unwrap();
        let result = convert(&input, FileFormat::Docx, &Options::new()).unwrap();
        let finding = result
            .report
            .findings_in(category)
            .find(|f| matches!(&f.reason, Reason::UnmappedSourceItem { name } if name == property))
            .unwrap_or_else(|| panic!("{path} {property}"));
        if category == Category::ParagraphFormatting {
            assert!(matches!(
                finding.location,
                Location::Paragraph { .. } | Location::ParagraphRange { count: 2.., .. }
            ));
        } else {
            assert!(matches!(finding.location, Location::Section { .. }));
        }
        let before = word_snapshot(&input, FileFormat::Doc);
        let after = word_snapshot(&result.output, FileFormat::Docx);
        assert_eq!(after.body, before.body, "{path}");
    }
}

#[test]
fn identical_adjacent_frame_losses_share_a_range_without_hiding_changes() {
    use litchi_convert::{Location, Reason, Story};
    let mut builder = litchi_doc::Builder::new();
    for width in [Some(72), Some(72), Some(72), Some(100), None, Some(100)] {
        builder
            .add_paragraph_with_format(
                "text",
                Default::default(),
                litchi_doc::ParagraphFormatting {
                    frame_width: width,
                    ..Default::default()
                },
            )
            .unwrap();
    }
    let source = builder.build().unwrap().to_bytes().unwrap();
    let result = convert(&source, FileFormat::Docx, &Options::new()).unwrap();
    assert_eq!(
        word_snapshot(&source, FileFormat::Doc).body,
        word_snapshot(&result.output, FileFormat::Docx).body
    );
    let locations = result
        .report
        .findings()
        .iter()
        .filter_map(|f| {
            matches!(&f.reason, Reason::UnmappedSourceItem{name} if name=="PAP.frame")
                .then_some(f.location)
        })
        .collect::<Vec<_>>();
    let story = Story::Main;
    assert_eq!(
        locations,
        [
            Location::ParagraphRange {
                story,
                first: 0,
                count: 3
            },
            Location::Paragraph { story, index: 3 },
            Location::Paragraph { story, index: 5 }
        ]
    );
    let limited = convert(
        &source,
        FileFormat::Docx,
        &Options::new().limits(litchi_convert::Limits::new().max_findings(1)),
    )
    .unwrap();
    assert_eq!(limited.report.findings()[0].location, locations[0]);
    assert_eq!(limited.report.omitted_findings(), 2);
}
