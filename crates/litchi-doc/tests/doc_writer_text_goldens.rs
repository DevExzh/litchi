//! Byte-exact goldens for the fresh DOC writer's text paths.
//!
//! Every fixture below was first written by the writer at `6d989cad63`, before
//! the single-pass UTF-16 text encoding, and its SHA-256 recorded here. The
//! spec-gap merge re-pinned each digest to the output of the incoming writer at
//! `a67a38abf2`, which changes the fresh DOC bytes but does not contain the
//! single-pass encoding: that writer and the merged writer produce identical
//! bytes for all nine fixtures, so the merged single-pass text paths still
//! reproduce a writer without them exactly. The same inputs must keep producing
//! the same bytes: ASCII, Latin-1, CJK and supplementary-plane text, empty
//! runs, runs longer than 64 KiB, field characters next to surrogate pairs, and
//! every story that carries text (main, table, header/footer, footnote,
//! endnote, comment, main and header text boxes, glossary and attached
//! glossary).

use litchi_core::validation::EvidenceDigest;
use litchi_doc::writer::{
    CharacterFormatting, CommentEntry, FloatingPosition, FootnoteEntry, Kind as DrawingKind,
    ParagraphFormatting, Shape as DrawingShape,
};
use litchi_doc::{
    Builder, GlossaryItem, GlossaryItemKind, GlossaryMetadata, GlossaryStyle,
    HeaderFooterParagraph, HeaderKind,
};
use std::io::Cursor;

const FIELD_BEGIN: char = '\u{13}';
const FIELD_SEPARATOR: char = '\u{14}';
const FIELD_END: char = '\u{15}';

fn repeat_to(seed: &str, bytes: usize) -> String {
    let mut text = String::with_capacity(bytes + seed.len());
    while text.len() < bytes {
        text.push_str(seed);
    }
    text
}

fn bold() -> CharacterFormatting {
    CharacterFormatting {
        bold: Some(true),
        ..CharacterFormatting::default()
    }
}

fn special() -> CharacterFormatting {
    CharacterFormatting {
        special: Some(true),
        ..CharacterFormatting::default()
    }
}

fn written(mut writer: Builder) -> Vec<u8> {
    let mut output = Cursor::new(Vec::new());
    writer.build().unwrap().write_to(&mut output).unwrap();
    output.into_inner()
}

fn ascii_paragraphs() -> Vec<u8> {
    let mut writer = Builder::new();
    writer.add_paragraph("").unwrap();
    writer.add_paragraph("a").unwrap();
    writer
        .add_paragraph("litchi deterministic ASCII paragraph")
        .unwrap();
    writer
        .add_paragraph(&repeat_to("ascii payload 0123456789 ", 20_000))
        .unwrap();
    writer
        .add_paragraph(&repeat_to("long run beyond 64 KiB. ", 70_001))
        .unwrap();
    writer
        .add_paragraph("\u{7f} control-adjacent \u{1} \u{8} \t tab")
        .unwrap();
    written(writer)
}

fn unicode_paragraphs() -> Vec<u8> {
    let mut writer = Builder::new();
    writer
        .add_paragraph("Latin-1: àéîõüçñ ÀÉÎÕÜÇÑ ß ÿ")
        .unwrap();
    writer.add_paragraph("CJK: 漢字かなカナ한국어").unwrap();
    writer.add_paragraph("Astral: 😀𝄞🦀").unwrap();
    writer.add_paragraph("😀").unwrap();
    writer
        .add_paragraph("\u{80}\u{7ff}\u{800}\u{ffff}\u{10000}\u{10ffff}")
        .unwrap();
    writer
        .add_paragraph(&repeat_to("混合 mixed ✓ 😀 text ", 90_000))
        .unwrap();
    writer
        .add_paragraph_runs(
            vec![
                (String::new(), bold()),
                ("A😀".to_string(), CharacterFormatting::default()),
                (String::new(), CharacterFormatting::default()),
                ("𝄞B".to_string(), bold()),
                ("ascii tail".to_string(), CharacterFormatting::default()),
                ("é".to_string(), bold()),
            ],
            ParagraphFormatting::default(),
        )
        .unwrap();
    writer
        .add_paragraph_runs(Vec::new(), ParagraphFormatting::default())
        .unwrap();
    written(writer)
}

fn main_story_fields() -> Vec<u8> {
    let mut writer = Builder::new();
    writer.add_paragraph("Before the fields").unwrap();
    writer
        .add_paragraph(&format!(
            "{FIELD_BEGIN} PAGE {FIELD_SEPARATOR}1{FIELD_END} ascii field"
        ))
        .unwrap();
    writer
        .add_paragraph(&format!(
            "😀{FIELD_BEGIN} HYPERLINK \"https://example.test\" {FIELD_SEPARATOR}link 🦀{FIELD_END}"
        ))
        .unwrap();
    writer
        .add_paragraph_runs(
            vec![
                (format!("𝄞{FIELD_BEGIN}"), special()),
                (" DATE ".to_string(), CharacterFormatting::default()),
                (format!("{FIELD_SEPARATOR}"), special()),
                ("héllo".to_string(), CharacterFormatting::default()),
                (format!("{FIELD_END}"), special()),
                ("after".to_string(), CharacterFormatting::default()),
            ],
            ParagraphFormatting::default(),
        )
        .unwrap();
    written(writer)
}

fn tables() -> Vec<u8> {
    let mut writer = Builder::new();
    writer.add_paragraph("Table follows").unwrap();
    let table = writer.add_table(2, 3).unwrap();
    writer
        .set_table_cell_text(table, 0, 0, "ascii cell")
        .unwrap();
    writer.set_table_cell_text(table, 0, 1, "").unwrap();
    writer.set_table_cell_text(table, 0, 2, "漢字 😀").unwrap();
    writer
        .set_table_cell_text(
            table,
            1,
            0,
            &format!("{FIELD_BEGIN} PAGE {FIELD_SEPARATOR}2{FIELD_END}"),
        )
        .unwrap();
    writer
        .set_table_cell_text(
            table,
            1,
            1,
            &format!("𝄞{FIELD_BEGIN} NUMPAGES {FIELD_SEPARATOR}9{FIELD_END}é"),
        )
        .unwrap();
    writer
        .set_table_cell_text(table, 1, 2, &repeat_to("wide cell ✓ ", 5_000))
        .unwrap();
    written(writer)
}

fn headers_and_footers() -> Vec<u8> {
    let mut writer = Builder::new();
    writer.add_paragraph("Body").unwrap();
    writer
        .set_odd_header_paragraphs(vec![
            HeaderFooterParagraph::plain("Odd header ascii"),
            HeaderFooterParagraph::field(" PAGE ", "1", CharacterFormatting::default()).unwrap(),
            HeaderFooterParagraph::from_runs(
                vec![
                    ("😀 ".to_string(), bold()),
                    (String::new(), CharacterFormatting::default()),
                    ("漢字".to_string(), CharacterFormatting::default()),
                ],
                ParagraphFormatting::default(),
            ),
        ])
        .unwrap();
    writer
        .set_even_header_paragraphs(vec![HeaderFooterParagraph::plain("Even 𝄞 header")])
        .unwrap();
    writer
        .set_odd_footer_paragraphs(vec![
            HeaderFooterParagraph::field(" NUMPAGES ", "héllo 🦀", bold()).unwrap(),
        ])
        .unwrap();
    writer
        .set_first_footer_paragraphs(vec![HeaderFooterParagraph::plain(repeat_to(
            "first footer ",
            3_000,
        ))])
        .unwrap();
    written(writer)
}

fn notes_and_comments() -> Vec<u8> {
    let mut writer = Builder::new();
    writer
        .add_paragraph("Reference text for notes and comments")
        .unwrap();
    writer
        .add_paragraph("Second paragraph with ünïcode 😀")
        .unwrap();
    writer.add_footnote(FootnoteEntry::new(1, "Footnote ascii", 1));
    writer.add_footnote(FootnoteEntry::new(3, "Footnote 🦀 astral", 1));
    writer.add_footnote(FootnoteEntry::new(5, "", 1));
    writer.add_endnote(FootnoteEntry::new(2, "Endnote 漢字", 1));
    writer.add_endnote(FootnoteEntry::new(40, repeat_to("endnote body ", 4_000), 1));
    writer.add_comment(CommentEntry::new(4, "Review 🦀", "Alice 😀", "A😀"));
    writer.add_comment(CommentEntry::new(6, "plain comment", "Bob", "BB"));
    writer.add_comment(CommentEntry::new(8, "", "Carol", "C"));
    written(writer)
}

fn text_boxes() -> Vec<u8> {
    let mut writer = Builder::new();
    writer.add_paragraph("Body with text boxes").unwrap();
    writer
        .set_odd_header_paragraphs(vec![HeaderFooterParagraph::plain("Header")])
        .unwrap();
    writer
        .insert_floating_text_box(
            DrawingShape::new(DrawingKind::Rectangle, 2000, 1000).unwrap(),
            FloatingPosition::new(1440, 1440),
            "Main box\nsecond line\r\nthird 😀\rfourth\r\r\nlast",
        )
        .unwrap();
    writer
        .insert_floating_text_box(
            DrawingShape::new(DrawingKind::Rectangle, 1000, 500).unwrap(),
            FloatingPosition::new(720, 720),
            "",
        )
        .unwrap();
    writer
        .insert_header_text_box(
            HeaderKind::Odd,
            DrawingShape::new(DrawingKind::Rectangle, 4000, 2000).unwrap(),
            FloatingPosition::new(1000, 500),
            "Watermark 漢字\nDraft 🦀",
        )
        .unwrap();
    writer.add_paragraph("After the boxes").unwrap();
    written(writer)
}

fn glossary_metadata() -> GlossaryMetadata {
    GlossaryMetadata::try_new(
        vec![
            GlossaryItem::try_new("greeting", GlossaryItemKind::NamedAutoText, Some(0), 0, 9)
                .unwrap(),
            GlossaryItem::try_new("teh", GlossaryItemKind::FormattedAutoCorrect, None, 9, 15)
                .unwrap(),
        ],
        vec![GlossaryStyle::try_new("Normal", 1).unwrap()],
        15,
        16,
        17,
    )
    .unwrap()
}

fn glossary_writer() -> Builder {
    let mut writer = Builder::new();
    writer.add_paragraph("Greeting").unwrap();
    writer.add_paragraph("World").unwrap();
    writer.add_paragraph("").unwrap();
    writer.add_paragraph("").unwrap();
    writer.set_glossary_metadata(glossary_metadata());
    writer
}

fn glossary_document() -> Vec<u8> {
    written(glossary_writer())
}

fn attached_glossary_template() -> Vec<u8> {
    let mut template = Builder::new();
    template.add_paragraph("Template body 😀").unwrap();
    template.set_attached_glossary(glossary_writer()).unwrap();
    written(template)
}

#[test]
fn fresh_doc_writer_text_paths_match_the_pinned_goldens() {
    // The digests include the unused directory entries, whose sibling and
    // child IDs fresh output writes as NOSTREAM.
    let fixtures: [(&str, fn() -> Vec<u8>, &str); 9] = [
        (
            "ascii_paragraphs",
            ascii_paragraphs,
            "58b9629b950db82db1a5308fc59b554a3be9787da2a75135f648ff6e5e55eeb8",
        ),
        (
            "unicode_paragraphs",
            unicode_paragraphs,
            "3fa35bde40e720d44d1dbee9606d060861e37cce9539323557b5d1ecbd5c6902",
        ),
        (
            "main_story_fields",
            main_story_fields,
            "334c5d34bb9867e7de7ce30af3df42e9720af253bad326f48a2e3d99293fd804",
        ),
        (
            "tables",
            tables,
            "99afe8472e2b8e307a6d9ac65de02aa080c7d4a7de4bc1c285699c7df849cf50",
        ),
        (
            "headers_and_footers",
            headers_and_footers,
            "dbab0eb895eea7746d932317c6712e361c137f1047b16756dbfcaa86a20a6dd3",
        ),
        (
            "notes_and_comments",
            notes_and_comments,
            "afb3710a7ff70360066a052b2a74e479e600fbf56c7f26d4be55ae4e49ed485c",
        ),
        (
            "text_boxes",
            text_boxes,
            "036e87699851642b1ea9d6d4b0bbd75d79de710203c25edfc8876b98f7f3cadf",
        ),
        (
            "glossary_document",
            glossary_document,
            "c10486928dcf16349a76dbe1be6d087f4ad18ddd84fec188ad2291285c0d9057",
        ),
        (
            "attached_glossary_template",
            attached_glossary_template,
            "ce07cb5ceb0d3e2021b2c7d6b4df566c6ec052909faa91887d6bcb09153ca2bf",
        ),
    ];
    let mut mismatches = Vec::new();
    for (name, build, expected) in fixtures {
        let first = build();
        assert_eq!(first, build(), "{name} is not deterministic");
        let actual = EvidenceDigest::of(&first).to_string();
        if actual != expected {
            mismatches.push(format!("{name}: {actual} ({} bytes)", first.len()));
        }
    }
    assert!(
        mismatches.is_empty(),
        "digest mismatches:\n{}",
        mismatches.join("\n")
    );
}

/// Writing the same writer twice gives the same bytes: the text stream is
/// built per write and nothing is left behind in the writer.
#[test]
fn a_writer_written_twice_writes_the_same_bytes() {
    let mut writer = Builder::new();
    writer.add_paragraph("once 😀").unwrap();
    writer
        .add_paragraph(&repeat_to("twice payload ", 40_000))
        .unwrap();
    let mut first = Cursor::new(Vec::new());
    writer.build().unwrap().write_to(&mut first).unwrap();
    let mut second = Cursor::new(Vec::new());
    writer.build().unwrap().write_to(&mut second).unwrap();
    assert_eq!(first.into_inner(), second.into_inner());
}
