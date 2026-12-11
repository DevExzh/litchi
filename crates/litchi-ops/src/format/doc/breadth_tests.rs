use crate::view::Mode;
use crate::{File, Key, open_bytes, props};
use base64::Engine as _;
use litchi_core::Position;
use litchi_doc::writer::{
    CharacterFormatting, FloatingPosition, ParagraphFormatting, Picture, TextRevision,
};
use litchi_doc::{Builder, Document};
use std::io::Cursor;
use std::path::Path;

fn fixture(path: &str) -> Vec<u8> {
    std::fs::read(
        Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data")
            .join(path),
    )
    .unwrap()
}

fn bytes(mut writer: Builder) -> Vec<u8> {
    let mut out = Cursor::new(Vec::new());
    writer.build().unwrap().write_to(&mut out).unwrap();
    out.into_inner()
}

fn prop(file: &File, path: &str, key: &str) -> Option<String> {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|v| v.key() == key)
        .map(|v| v.to_string())
}

fn paragraph_contents(doc: &Document) -> Vec<(String, String, Vec<(String, String)>)> {
    doc.paragraphs()
        .unwrap()
        .iter()
        .map(|p| {
            let runs = p
                .runs()
                .unwrap()
                .iter()
                .map(|r| {
                    (
                        r.text().unwrap().to_owned(),
                        format!("{:?}", r.properties()),
                    )
                })
                .collect();
            (
                p.text().unwrap().to_owned(),
                format!("{:?}", p.properties()),
                runs,
            )
        })
        .collect()
}

#[test]
fn paragraph_assignment_preserves_other_stories_and_formats() {
    for path in [
        "ole/doc/pictures_escher.doc",
        "govdocs1/doc/798311.doc",
        "govdocs1/doc/168065.doc",
        "ole/doc/ThreeColHead.doc",
        "ole/doc/tdf71749_with_footnote.doc",
        "ole/doc/ThreeColFoot.doc",
        "govdocs1/doc/102760.doc",
        "govdocs1/doc/500883.doc",
    ] {
        let source = fixture(path);
        let before = litchi_doc::Package::from_bytes(&source).unwrap().document();
        let target = before
            .body_paragraph(Position::new(0))
            .unwrap()
            .unwrap()
            .cp_range()
            .unwrap()
            .start();
        let paragraphs = before.paragraphs().unwrap();
        let at = paragraphs
            .iter()
            .position(|p| p.cp_range().is_some_and(|r| r.start() == target))
            .unwrap();
        let mut expected = paragraph_contents(&before);
        let raw = expected.remove(at).0;
        let file = open_bytes(source.clone()).unwrap();
        assert_eq!(file.to_bytes().unwrap(), source);
        let edited = file
            .set("/body/p[1]", props! {Key::wire("text")=>"Edited text"})
            .unwrap_or_else(|e| panic!("{path}: {e}"));
        let after = litchi_doc::Package::from_bytes(&edited.to_bytes().unwrap())
            .unwrap()
            .document();
        let mut actual = paragraph_contents(&after);
        let changed = actual.remove(at).0;
        assert!(changed.contains("Edited text"), "{path}");
        let marks = |text: &str| {
            text.chars()
                .filter(|ch| matches!(ch, '\x01' | '\x08' | '\x13'..='\x15'))
                .collect::<String>()
        };
        assert_eq!(marks(&raw), marks(&changed), "{path}");
        assert_eq!(actual, expected, "{path}");
        assert_eq!(
            before.fields().unwrap().len(),
            after.fields().unwrap().len(),
            "{path}"
        );
        assert_eq!(
            before.shape_positions().len(),
            after.shape_positions().len(),
            "{path}"
        );
    }
}

#[test]
fn form_fields_are_addressable_by_name_and_in_both_views() {
    let file = open_bytes(fixture("microsoft-office/word/word-legacy-form.doc")).unwrap();
    assert_eq!(file.query("formfield").unwrap().count(), 3);
    assert_eq!(
        prop(&file, "/formfield[@name=FixtureText010]", "value").as_deref(),
        Some("FORM_VALUE_010")
    );
    assert_eq!(
        prop(&file, "/formfield[2]", "type").as_deref(),
        Some("checkbox")
    );
    // The check box keeps `iRes` 25, so its default state applies.
    assert_eq!(
        prop(&file, "/formfield[2]", "checked").as_deref(),
        Some("true")
    );
    assert_eq!(
        prop(&file, "/formfield[3]", "type").as_deref(),
        Some("dropdown")
    );
    let forms = serde_json::to_value(file.view_json(Mode::Forms).unwrap()).unwrap();
    assert_eq!(forms["forms"].as_array().unwrap().len(), 3);
    assert!(file.view(Mode::Forms).unwrap().contains("FixtureText010"));
}

#[test]
fn accept_and_reject_text_revisions_match_the_native_ranges() {
    let mut writer = Builder::new();
    writer
        .add_paragraph_runs(
            vec![
                ("left".into(), CharacterFormatting::default()),
                (
                    "inserted".into(),
                    CharacterFormatting {
                        insertion_revision: Some(TextRevision::new("Editor")),
                        ..Default::default()
                    },
                ),
                (
                    "deleted".into(),
                    CharacterFormatting {
                        deletion_revision: Some(TextRevision::new("Reviewer")),
                        ..Default::default()
                    },
                ),
                ("right".into(), CharacterFormatting::default()),
            ],
            ParagraphFormatting::default(),
        )
        .unwrap();
    let source = bytes(writer);
    for (kind, text, action, keeps) in [
        ("ins", "inserted", "accept", true),
        ("ins", "inserted", "reject", false),
        ("del", "deleted", "accept", false),
        ("del", "deleted", "reject", true),
    ] {
        let file = open_bytes(source.clone()).unwrap();
        let path = format!("/revision[@type={kind}]");
        assert_eq!(
            file.get(path.as_str())
                .unwrap()
                .view()
                .text()
                .unwrap()
                .as_deref(),
            Some(text)
        );
        let edited = file
            .set(path.as_str(), props! {Key::wire("action")=>action})
            .unwrap();
        let reopened = open_bytes(edited.to_bytes().unwrap()).unwrap();
        assert_eq!(reopened.query("revision").unwrap().count(), 1);
        assert_eq!(reopened.text().unwrap().contains(text), keeps);
    }
}

#[test]
fn replace_inline_and_floating_bitmaps_and_refuse_incompatible_payloads() {
    const RED: &str = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAAD0lEQVR4AQEEAPv/AP8AAAMBAQCNHeWCAAAAAElFTkSuQmCC";
    const GREEN: &str = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAAD0lEQVR4AQEEAPv/AAD/AAICAQBBFd1CAAAAAElFTkSuQmCC";
    let decode = |s| base64::engine::general_purpose::STANDARD.decode(s).unwrap();
    let mut writer = Builder::new();
    writer
        .insert_picture(Picture::new(decode(RED)).unwrap())
        .unwrap();
    writer
        .insert_floating_picture(
            Picture::new(decode(RED)).unwrap(),
            FloatingPosition::new(120, 720),
        )
        .unwrap();
    let file = open_bytes(bytes(writer)).unwrap();
    assert_eq!(file.query("picture").unwrap().count(), 2);
    for (i, floating) in [(1, false), (2, true)] {
        let path = format!("/body/p[{i}]/picture[1]");
        assert_eq!(
            prop(&file, &path, "floating").as_deref(),
            Some(if floating { "true" } else { "false" })
        );
        let src = format!("data:image/png;base64,{GREEN}");
        let edited = file
            .set(path.as_str(), props! {Key::wire("src")=>src.as_str()})
            .unwrap();
        let doc = litchi_doc::Package::from_bytes(&edited.to_bytes().unwrap())
            .unwrap()
            .document();
        for (index, para) in doc.paragraphs().unwrap().iter().enumerate() {
            let runs = para.runs().unwrap();
            let image = runs[0].image().unwrap();
            assert_eq!(
                doc.image_data(image).unwrap().data().unwrap(),
                decode(if index + 1 == i { GREEN } else { RED })
            );
        }
        let invalid = file
            .set(
                path.as_str(),
                props! {Key::wire("src")=>"data:image/png;base64,Zm9v"},
            )
            .unwrap_err();
        assert_eq!(invalid.code(), crate::Code::UnsupportedCapability);
    }
}

#[test]
fn mixed_formatting_crosses_fkp_pages_and_inherits_the_starting_run() {
    let mut writer = Builder::new();
    let first = CharacterFormatting {
        bold: Some(true),
        highlight: Some(litchi_doc::parts::chp::HighlightColor::Yellow),
        hidden: Some(true),
        double_strike: Some(true),
        ..Default::default()
    };
    let second = CharacterFormatting {
        italic: Some(true),
        ..Default::default()
    };
    let runs = (0..180)
        .map(|i| {
            (
                "x".to_owned(),
                if i % 2 == 0 {
                    first.clone()
                } else {
                    second.clone()
                },
            )
        })
        .collect();
    writer
        .add_paragraph_runs(runs, ParagraphFormatting::default())
        .unwrap();
    writer.add_paragraph("untouched").unwrap();
    let original = bytes(writer);
    let pages = |bytes: &[u8]| {
        let document = litchi_doc::Package::from_bytes(bytes).unwrap().document();
        let (_, len) = document.fib().get_table_pointer(12).unwrap();
        (len - 4) / 8
    };
    assert!(pages(&original) > 1);
    let file = open_bytes(original).unwrap();
    let edited = file
        .set("/body/p[1]", props! {Key::wire("text")=>"replacement"})
        .unwrap();
    let result = edited.to_bytes().unwrap();
    assert!(pages(&result) > 1);
    let reopened = open_bytes(result).unwrap();
    for (key, value) in [
        ("bold", "true"),
        ("highlight", "yellow"),
        ("hidden", "true"),
        ("dstrike", "true"),
    ] {
        assert_eq!(
            prop(&file, "/body/p[1]/r[1]", key).as_deref(),
            Some(value),
            "source {key}"
        );
        assert_eq!(
            prop(&reopened, "/body/p[1]/r[1]", key).as_deref(),
            Some(value),
            "edited {key}"
        );
        assert_eq!(
            prop(&file, "/body/p[2]/r[1]", key),
            prop(&reopened, "/body/p[2]/r[1]", key)
        );
    }
}

#[test]
fn the_first_body_edit_addresses_the_empty_paragraph_after_the_last_table_row() {
    let file = open_bytes(fixture("govdocs1/doc/828223.doc")).unwrap();
    assert!(file.find("/body/p[2]").unwrap().is_none());
    let table_path = "/body/tbl[1]";
    let before = file.get(table_path).unwrap().view().child_count().unwrap();
    let edited = file
        .set("/body/p[1]", props! {Key::wire("text")=>"marker"})
        .unwrap();
    let reopened = open_bytes(edited.to_bytes().unwrap()).unwrap();
    assert_eq!(
        reopened
            .get("/body/p[1]")
            .unwrap()
            .view()
            .text()
            .unwrap()
            .as_deref(),
        Some("marker")
    );
    assert!(reopened.find("/body/p[2]").unwrap().is_none());
    assert_eq!(
        reopened
            .get(table_path)
            .unwrap()
            .view()
            .child_count()
            .unwrap(),
        before
    );
}

#[test]
fn comment_anchor_uses_the_range_start_or_the_point_reference() {
    use litchi_doc::writer::CommentEntry;

    for (entry, expected) in [
        (
            CommentEntry::new(10, "Review", "Alice", "A").with_range(0, 10),
            "/body/p[1]",
        ),
        (CommentEntry::new(10, "Review", "Alice", "A"), "/body/p[2]"),
    ] {
        let mut writer = Builder::new();
        writer.add_paragraph("First 😀").unwrap();
        writer.add_paragraph("Second").unwrap();
        writer.add_comment(entry);
        let file = open_bytes(bytes(writer)).unwrap();
        assert_eq!(
            prop(&file, "/comments/comment[1]", "anchoredTo").as_deref(),
            Some(expected)
        );
    }
}

#[test]
fn comment_anchor_follows_the_last_addressable_paragraph_in_a_table() {
    use litchi_doc::writer::CommentEntry;

    let mut writer = Builder::new();
    let table = writer.add_table_in_flow(1, 2).unwrap();
    writer.set_table_cell_text(table, 0, 0, "one").unwrap();
    writer.set_table_cell_text(table, 0, 1, "two").unwrap();
    writer.add_paragraph("After").unwrap();
    writer.add_comment(CommentEntry::new(10, "Review", "Alice", "A").with_range(4, 6));
    let file = open_bytes(bytes(writer)).unwrap();
    let path = "/body/tbl[1]/tr[1]/tc[2]/p[1]";
    assert_eq!(
        prop(&file, "/comments/comment[1]", "anchoredTo").as_deref(),
        Some(path)
    );
    let File::Doc(doc) = &file else {
        unreachable!()
    };
    let row_mark = doc
        .reader()
        .unwrap()
        .body_blocks()
        .unwrap()
        .table(Position::new(0))
        .unwrap()
        .unwrap()
        .cp_range()
        .unwrap()
        .end()
        - 1;
    assert_eq!(
        super::marks::anchor_path(doc, row_mark).as_deref(),
        Some(path)
    );
    assert!(file.get(path).is_ok());
}

#[test]
fn comment_positions_in_other_stories_or_past_the_file_use_the_last_body_paragraph() {
    use litchi_doc::writer::{CommentEntry, FootnoteEntry, Kind, Shape};
    use litchi_ole_common::object::Package;

    for ranged in [false, true] {
        let mut writer = Builder::new();
        writer.add_paragraph("First").unwrap();
        writer
            .insert_floating_text_box(
                Shape::new(Kind::Rectangle, 1000, 500).unwrap(),
                FloatingPosition::new(0, 0),
                "Text box",
            )
            .unwrap();
        writer.add_paragraph("Last").unwrap();
        writer.set_odd_header("Header");
        writer.add_footnote(FootnoteEntry::new(0, "Footnote", 1));
        let comment = CommentEntry::new(2, "Review", "Alice", "A");
        writer.add_comment(if ranged {
            comment.with_range(0, 1)
        } else {
            comment
        });
        let data = bytes(writer);
        let reader = litchi_doc::Package::from_bytes(&data).unwrap().document();
        let fib = reader.fib();
        let last = reader
            .body_blocks()
            .unwrap()
            .count(litchi_doc::StoryBlockKind::Paragraph);
        let expected = format!("/body/p[{last}]");
        for cp in [
            fib.get_header_range().unwrap().0,
            fib.get_footnote_range().unwrap().0,
            fib.get_textbox_range().unwrap().0,
            u32::MAX,
        ] {
            let mut editor = Package::open(data.clone()).unwrap().edit().unwrap();
            let path = [if fib.which_table_stream() {
                "1Table"
            } else {
                "0Table"
            }
            .to_owned()];
            let mut table = editor.stream(&path).unwrap().to_vec();
            for index in if ranged { &[42, 43][..] } else { &[4][..] } {
                let offset = fib.get_table_pointer(*index).unwrap().0 as usize;
                table[offset..offset + 4].copy_from_slice(&cp.to_le_bytes());
            }
            editor.put_stream(&path, table).unwrap();
            let mut output = Vec::new();
            editor
                .commit()
                .unwrap()
                .into_package()
                .write_to(&mut output)
                .unwrap();
            let file = open_bytes(output).unwrap();
            assert_eq!(
                prop(&file, "/comments/comment[1]", "anchoredTo").as_deref(),
                Some(expected.as_str()),
                "ranged={ranged}, cp={cp}"
            );
            assert!(file.get(expected.as_str()).is_ok());
            let crate::ToleranceReport::Doc(report) = file.tolerance_report().unwrap() else {
                unreachable!()
            };
            if !ranged || cp > fib.get_main_doc_range().1 {
                assert!(report.defects().iter().any(|entry| entry.defect
                    == litchi_doc::Defect::Comment(
                        litchi_doc::CommentDefect::PositionOutsideMainStory
                    )));
            }
        }
    }
}

#[test]
fn comment_ranges_and_direct_paragraph_and_cell_geometry_are_projected() {
    use litchi_doc::parts::pap::{Border, BorderStyle, Borders};
    use litchi_doc::parts::tap::{CellShading, ShadingPattern};
    let file = open_bytes(fixture(
        "microsoft-office/word/word-document-protection.doc",
    ))
    .unwrap();
    let comment = "/comments/comment[1]";
    // DOCX's key: the paragraph holding the commented range's start.
    assert_eq!(
        prop(&file, comment, "anchoredTo").as_deref(),
        Some("/body/p[4]")
    );
    assert_eq!(prop(&file, comment, "rangeStart"), None);
    assert_eq!(
        prop(&file, comment, "date").as_deref(),
        Some("2026-10-15T16:20:00")
    );
    let mut writer = Builder::new();
    writer
        .add_paragraph_runs(
            vec![("layout".into(), CharacterFormatting::default())],
            ParagraphFormatting {
                line_spacing: Some(litchi_doc::writer::LineSpacing {
                    dya_line: 360,
                    is_multiple: true,
                }),
                borders: Borders {
                    top: Some(Border {
                        style: BorderStyle::Double,
                        width: 8,
                        color: Some((0xff, 0, 0)),
                        spacing: 2,
                        shadow: false,
                        frame: false,
                    }),
                    ..Default::default()
                },
                shading: Some(CellShading {
                    foreground_color: None,
                    background_color: Some((0, 255, 0)),
                    pattern: ShadingPattern::Auto,
                }),
                ..Default::default()
            },
        )
        .unwrap();
    let file = open_bytes(bytes(writer)).unwrap();
    assert_eq!(
        prop(&file, "/body/p[1]", "lineSpacing").as_deref(),
        Some("1.5x")
    );
    assert_eq!(
        prop(&file, "/body/p[1]", "border.top").as_deref(),
        Some("double;8;FF0000;2")
    );
    assert!(
        prop(&file, "/body/p[1]", "shading")
            .unwrap()
            .contains("00FF00")
    );
    let table = open_bytes(fixture("ole/doc/table-merged-cells.doc")).unwrap();
    assert!(prop(&table, "/body/tbl[1]/tr[1]/tc[1]", "width").is_some());
    assert!(table.query("tc").unwrap().map(|n| n.unwrap()).any(|n| {
        n.view()
            .format()
            .unwrap()
            .any(|p| matches!(p.key(), "vmerge" | "hmerge") && p.to_string() == "restart")
    }));
}

#[test]
fn field_results_keep_the_instruction_and_ambiguous_object_splices_are_atomic() {
    let bytes = fixture("ole/doc/hyperlink.doc");
    let before = litchi_doc::Package::from_bytes(&bytes).unwrap();
    let doc = before.document();
    let fields = doc.fields().unwrap();
    let old = doc.body_paragraph_text(Position::new(0)).unwrap().unwrap();
    let replacement = old.replace("Hyperlink text", "New link title");
    let after = open_bytes(bytes.clone())
        .unwrap()
        .set(
            "/body/p[1]",
            props! {Key::wire("text")=>replacement.as_str()},
        )
        .unwrap();
    let reopened = litchi_doc::Package::from_bytes(&after.to_bytes().unwrap())
        .unwrap()
        .document();
    let updated = reopened.fields().unwrap();
    assert_eq!(updated.len(), fields.len());
    assert_eq!(updated[0].instruction, fields[0].instruction);
    assert_eq!(updated[0].field.start_cp, fields[0].field.start_cp);
    assert_eq!(updated[0].field.separator_cp, fields[0].field.separator_cp);
    assert_eq!(updated[0].field.end_cp, fields[0].field.end_cp);
    assert_eq!(
        reopened.body_paragraph_text(Position::new(0)).unwrap(),
        Some(replacement.as_str())
    );
    let mut raw = before.edit().unwrap();
    assert!(
        raw.replace_paragraph(Position::new(0), "delete the anchors")
            .is_err()
    );
    assert_eq!(raw.commit().unwrap().package().to_bytes().unwrap(), bytes);
}

#[test]
fn proofing_rechecks_the_new_text_and_preserves_surrounding_status() {
    use litchi_doc::{
        ProofingEntry, ProofingFeature, ProofingState, ProofingStateTable, ProofingStatus,
        ProofingTables,
    };
    let status = |state, error| {
        ProofingStatus::try_new(ProofingFeature::Spelling, state, error, false, false).unwrap()
    };
    let clean = status(ProofingState::Clean, false);
    let error = status(ProofingState::UnknownWord, true);
    let mut writer = Builder::new();
    writer.add_paragraph("teh cat").unwrap();
    writer.add_paragraph("untouched").unwrap();
    let checking = ProofingStateTable::try_new(
        ProofingFeature::Spelling,
        vec![ProofingEntry::new(0, error), ProofingEntry::new(3, clean)],
        17,
    )
    .unwrap();
    writer.set_proofing_tables(ProofingTables::try_new(Some(checking), None).unwrap());
    let source = litchi_doc::Package::from_bytes(&bytes(writer)).unwrap();
    let mut edit = source.edit().unwrap();
    edit.replace_paragraph(Position::new(0), "new").unwrap();
    let commit = edit.commit().unwrap();
    // The adjustment is reported with the edit, not as a read repair.
    assert!(
        commit
            .patch()
            .advisory_adjustments()
            .iter()
            .any(|a| a.fib_index == 55)
    );
    assert!(commit.package().document().tolerance_report().is_clean());
    // Replaying the edit reproduces the adjusted tables.
    let limits = litchi_core::PatchLimits::new(
        litchi_core::BlobLimits::new(8, 1 << 20, 1 << 22),
        1 << 22,
        16,
        8,
        16 * 1024,
        1 << 22,
    );
    let durable = commit.patch().to_durable(limits).unwrap();
    assert_eq!(
        source
            .apply_durable(&durable)
            .unwrap()
            .package()
            .to_bytes()
            .unwrap(),
        commit.package().to_bytes().unwrap()
    );
    let reopened = litchi_doc::Package::from_bytes(&commit.package().to_bytes().unwrap())
        .unwrap()
        .document();
    let spelling = reopened.proofing_tables().unwrap().spelling().unwrap();
    let first = spelling.range(0).unwrap();
    assert_eq!(
        (first.start_cp(), first.end_cp(), first.status().state()),
        (0, 3, ProofingState::Dirty)
    );
    assert!(
        spelling
            .ranges()
            .any(|r| r.start_cp() == 3 && r.status() == clean)
    );
}

#[test]
fn editing_within_a_mixed_paragraph_preserves_the_prefix_and_suffix_runs() {
    let mut writer = Builder::new();
    writer
        .add_paragraph_runs(
            vec![
                (
                    "first ".to_owned(),
                    CharacterFormatting {
                        bold: Some(true),
                        ..Default::default()
                    },
                ),
                (
                    "middle".to_owned(),
                    CharacterFormatting {
                        italic: Some(true),
                        ..Default::default()
                    },
                ),
                (
                    " last".to_owned(),
                    CharacterFormatting {
                        underline: Some(true),
                        ..Default::default()
                    },
                ),
            ],
            ParagraphFormatting::default(),
        )
        .unwrap();
    let file = open_bytes(bytes(writer)).unwrap();
    for replacement in ["first mended last", "first substituted last"] {
        let changed = file
            .set("/body/p[1]", props! {Key::wire("text")=>replacement})
            .unwrap();
        let doc = litchi_doc::Package::from_bytes(&changed.to_bytes().unwrap())
            .unwrap()
            .document();
        let paragraph = doc.body_paragraph(Position::new(0)).unwrap().unwrap();
        assert_eq!(paragraph.text().unwrap(), replacement);
        let mut bold = String::new();
        let mut italic = String::new();
        let mut underlined = String::new();
        for run in paragraph.runs().unwrap() {
            if run.bold() == Some(true) {
                bold.push_str(run.text().unwrap());
            }
            if run.italic() == Some(true) {
                italic.push_str(run.text().unwrap());
            }
            if run.underline() == Some(true) {
                underlined.push_str(run.text().unwrap());
            }
        }
        assert_eq!(bold, "first ");
        assert_eq!(
            italic,
            replacement
                .trim_start_matches("first ")
                .trim_end_matches(" last")
        );
        assert_eq!(underlined, " last");
    }
}

/// The writer supplies the section PLC and the PAPX on either side. Use a
/// section mark at the end of the requested paragraph in its original piece.
fn section_followed_by_table(heading: &str, prior_table: bool) -> Vec<u8> {
    use litchi_cfb::{OleFile, OleFileLimits, OleWriter};
    use litchi_doc::parts::piece_table::PieceTable;
    let mut builder = Builder::new();
    if prior_table {
        // A flow table already supplies the following empty paragraph.
        builder.add_table_in_flow(1, 1).unwrap();
    } else {
        builder.add_paragraph(heading).unwrap();
    }
    builder.add_table_in_flow(1, 1).unwrap();
    let paragraph = builder
        .build()
        .unwrap()
        .document()
        .body_paragraph(Position::new(0))
        .unwrap()
        .unwrap();
    assert_eq!(paragraph.text().unwrap(), heading);
    let end = paragraph.cp_range().unwrap().end();
    builder.add_section_break_at_cp(end).unwrap();
    let source = bytes(builder);
    let doc = litchi_doc::Package::from_bytes(&source).unwrap().document();
    let mut ole = OleFile::open(Cursor::new(source), OleFileLimits::default()).unwrap();
    let table_name = if doc.fib().which_table_stream() {
        "1Table"
    } else {
        "0Table"
    };
    let table = ole.open_stream(&[table_name]).unwrap();
    let (offset, len) = doc.fib().get_table_pointer(33).unwrap();
    let pieces = PieceTable::parse(&table[offset as usize..(offset + len) as usize]).unwrap();
    let fc = pieces.cp_to_fc(end - 1).unwrap() as usize;
    let mut writer = OleWriter::new();
    for path in ole.list_streams() {
        let names = path.iter().map(String::as_str).collect::<Vec<_>>();
        let mut data = ole.open_stream(&names).unwrap();
        if names == ["WordDocument"] {
            assert_eq!(data[fc], b'\r');
            data[fc] = 0x0c;
        }
        writer.create_stream(&names, &data).unwrap();
    }
    let mut output = Cursor::new(Vec::new());
    writer.write_to(&mut output).unwrap();
    output.into_inner()
}

#[test]
fn a_section_before_a_table_preserves_the_body_paragraph_identity() {
    for (heading, prior_table) in [("first", false), ("", false), ("", true)] {
        let input = section_followed_by_table(heading, prior_table);
        let doc = litchi_doc::Package::from_bytes(&input).unwrap().document();
        assert_eq!(
            doc.paragraph_count().unwrap(),
            doc.paragraphs().unwrap().len()
        );
        assert_eq!(
            doc.paragraph_count().unwrap(),
            doc.paragraphs_iter().count()
        );
        let blocks = doc.body_blocks().unwrap();
        let tables = 1 + usize::from(prior_table);
        assert_eq!(blocks.count(litchi_doc::StoryBlockKind::Table), tables);
        assert_eq!(doc.table_count().unwrap(), tables);
        assert_eq!(doc.tables().unwrap().len(), tables);
        let file = open_bytes(input).unwrap();
        let tail = if prior_table {
            assert_eq!(blocks.count(litchi_doc::StoryBlockKind::Paragraph), 1);
            "/body/p[1]"
        } else {
            assert_eq!(blocks.count(litchi_doc::StoryBlockKind::Paragraph), 2);
            assert_eq!(
                file.get("/body/p[1]")
                    .unwrap()
                    .view()
                    .text()
                    .unwrap()
                    .as_deref(),
                Some(heading)
            );
            assert_eq!(
                file.set("/body/p[1]", props! {Key::wire("text")=>"wrong"})
                    .unwrap_err()
                    .code(),
                crate::Code::UnsupportedCapability
            );
            "/body/p[2]"
        };
        let edited = file
            .set(tail, props! {Key::wire("text")=>"changed"})
            .unwrap();
        let run = format!("{tail}/r[1]");
        let formatted = edited
            .edit(|tx| {
                tx.set(tail, props! {Key::wire("bold")=>true})?;
                tx.set(run.as_str(), props! {Key::wire("highlight")=>"yellow"})?;
                Ok::<_, crate::Error>(())
            })
            .unwrap()
            .into_file();
        let reopened = open_bytes(formatted.to_bytes().unwrap()).unwrap();
        assert_eq!(prop(&reopened, &run, "bold").as_deref(), Some("true"));
        assert_eq!(
            prop(&reopened, &run, "highlight").as_deref(),
            Some("yellow")
        );
        let reopened = open_bytes(edited.to_bytes().unwrap()).unwrap();
        assert_eq!(
            reopened
                .get(tail)
                .unwrap()
                .view()
                .text()
                .unwrap()
                .as_deref(),
            Some("changed")
        );
    }
}

#[test]
fn an_unreadable_picture_is_listed_without_a_payload() {
    for (path, anchor) in [
        ("ole/doc/testPictures.doc", "/body/p[6]/picture"),
        ("microsoft-office/word/word-vector-diagram.doc", ""),
        (
            "poi/test-data/document/ca.kwsymphony.www_education_School_Concert_Seat_Booking_Form_2011-12.doc",
            "",
        ),
    ] {
        let file = open_bytes(fixture(path)).unwrap();
        let pictures: Vec<_> = file
            .query("picture")
            .unwrap()
            .map(|node| node.unwrap())
            .collect();
        assert!(!pictures.is_empty(), "{path}");
        let payloadless = pictures
            .iter()
            .filter(|node| !node.view().format().unwrap().any(|v| v.key() == "format"))
            .count();
        assert!(payloadless > 0, "{path}");
        if !anchor.is_empty() {
            assert!(file.query(anchor).unwrap().count() > 0);
        }
    }
}

#[test]
fn an_embedded_object_preview_reads_its_program_and_refuses_a_new_source() {
    let source = fixture("microsoft-office/word/word-visual-objects.doc");
    let file = open_bytes(source.clone()).unwrap();
    let path = "/body/p[9]/picture[1]";
    assert_eq!(
        prop(&file, path, "progId").as_deref(),
        Some("Excel.Chart.8")
    );
    assert_eq!(prop(&file, "/body/p[3]/picture[1]", "progId"), None);
    let doc = litchi_doc::Package::from_bytes(&source).unwrap().document();
    let cp: u32 = prop(&file, path, "start").unwrap().parse().unwrap();
    let image = doc
        .paragraphs()
        .unwrap()
        .iter()
        .flat_map(|p| p.runs().unwrap())
        .find(|run| run.cp_range().is_some_and(|r| r.start() == cp))
        .and_then(|run| run.image().copied())
        .unwrap();
    // The preview's own bytes: a payload the bitmap slot accepts.
    let same = doc.image_data(&image).unwrap().data().unwrap().to_vec();
    let src = format!(
        "data:image/png;base64,{}",
        base64::engine::general_purpose::STANDARD.encode(&same)
    );
    let refused = file
        .set(path, props! {Key::wire("src")=>src.as_str()})
        .unwrap_err();
    assert_eq!(refused.code(), crate::Code::UnsupportedCapability);
    let package = litchi_doc::Package::from_bytes(&source).unwrap();
    let mut edit = package.edit().unwrap();
    let refusal = edit.replace_picture_payload(cp, None, &same).unwrap_err();
    assert!(
        format!("{refusal:?}").contains("InlinePictureOrObjectPreview"),
        "{refusal:?}"
    );
}

#[test]
fn separate_changes_in_a_mixed_paragraph_keep_the_runs_between_them() {
    let file = open_bytes(fixture("microsoft-office/word/word-text-structure.doc")).unwrap();
    let text = "Formatting sample: boldX italic underline strikethroughY.";
    let changed = file
        .set("/body/p[4]", props! {Key::wire("text")=>text})
        .unwrap();
    let doc = litchi_doc::Package::from_bytes(&changed.to_bytes().unwrap())
        .unwrap()
        .document();
    let paragraph = doc.body_paragraph(Position::new(3)).unwrap().unwrap();
    assert_eq!(paragraph.text().unwrap().trim_end_matches('\r'), text);
    let mut formatted = [const { String::new() }; 4];
    for run in paragraph.runs().unwrap() {
        for (slot, on) in formatted.iter_mut().zip([
            run.bold() == Some(true),
            run.italic() == Some(true),
            run.underline() == Some(true),
            run.strikethrough() == Some(true),
        ]) {
            if on {
                slot.push_str(run.text().unwrap());
            }
        }
    }
    assert_eq!(formatted[1], "italic");
    assert_eq!(formatted[2], "underline");
    // Text typed after the last character of a run continues that run.
    assert_eq!(formatted[0], "boldX");
    assert_eq!(formatted[3], "strikethroughY");
}

#[test]
fn text_typed_into_a_clean_proofing_range_is_checked_again() {
    use litchi_doc::{
        ProofingEntry, ProofingFeature, ProofingState, ProofingStateTable, ProofingStatus,
        ProofingTables,
    };
    let clean = ProofingStatus::try_new(
        ProofingFeature::Spelling,
        ProofingState::Clean,
        false,
        false,
        false,
    )
    .unwrap();
    let mut writer = Builder::new();
    writer.add_paragraph("the cat").unwrap();
    writer.add_paragraph("untouched").unwrap();
    let checking = ProofingStateTable::try_new(
        ProofingFeature::Spelling,
        vec![ProofingEntry::new(0, clean)],
        17,
    )
    .unwrap();
    writer.set_proofing_tables(ProofingTables::try_new(Some(checking), None).unwrap());
    let file = open_bytes(bytes(writer)).unwrap();
    let changed = file
        .set("/body/p[1]", props! {Key::wire("text")=>"the big cat"})
        .unwrap();
    let reopened = litchi_doc::Package::from_bytes(&changed.to_bytes().unwrap())
        .unwrap()
        .document();
    let spelling = reopened.proofing_tables().unwrap().spelling().unwrap();
    let states: Vec<_> = spelling
        .ranges()
        .map(|r| (r.start_cp(), r.end_cp(), r.status().state()))
        .collect();
    assert!(
        states
            .iter()
            .any(|&(start, end, state)| start <= 4 && 8 <= end && state == ProofingState::Dirty),
        "{states:?}"
    );
    assert!(
        states
            .iter()
            .any(|&(_, end, state)| end == 21 && state == ProofingState::Clean),
        "{states:?}"
    );
}

#[test]
fn separate_changes_in_one_paragraph_are_written_once() {
    let source = fixture("ole/doc/trigonometric_ratios.doc");
    let file = open_bytes(source.clone()).unwrap();
    let doc = litchi_doc::Package::from_bytes(&source).unwrap().document();
    let paragraph = doc.body_paragraph(Position::new(500)).unwrap().unwrap();
    let text = paragraph.text().unwrap().trim_end_matches('\r').to_owned();
    let words = text.split(' ').collect::<Vec<_>>();
    let edited = |changes: usize| {
        let step = words.len() / (changes + 1);
        let changed = words
            .iter()
            .enumerate()
            .map(|(index, word)| {
                if index > 0 && index % step == 0 && index / step <= changes {
                    format!("{word}Q")
                } else {
                    (*word).to_owned()
                }
            })
            .collect::<Vec<_>>()
            .join(" ");
        let bytes = file
            .set("/body/p[501]", props! {Key::wire("text")=>changed.as_str()})
            .unwrap()
            .to_bytes()
            .unwrap();
        let reopened = litchi_doc::Package::from_bytes(&bytes).unwrap().document();
        let paragraph = reopened
            .body_paragraph(Position::new(500))
            .unwrap()
            .unwrap();
        assert_eq!(paragraph.text().unwrap().trim_end_matches('\r'), changed);
        bytes.len()
    };
    let one = edited(1);
    let eight = edited(8);
    // Each publication rewrites the character formatting pages and appends
    // the piece and position tables; eight changes must not repeat that.
    assert!(
        eight <= one + 8 * 1024,
        "one change: {one} bytes, eight changes: {eight} bytes"
    );
}

#[test]
fn every_advertised_doc_underline_token_is_writable() {
    let file = open_bytes(fixture("ole/doc/HeaderFooterUnicode.doc")).unwrap();
    let path = "/body/p[1]/r[1]";
    for &token in super::spec::UNDERLINE.values() {
        let set = file
            .set(path, props! { Key::wire("underline") => token })
            .unwrap();
        let reopened = open_bytes(set.to_bytes().unwrap()).unwrap();
        assert_eq!(
            prop(&reopened, path, "underline")
                .as_deref()
                .unwrap_or("none"),
            token
        );
    }
}
