//! Headers, footers and fields of any length in every story.
#![allow(clippy::unwrap_used, reason = "fixed fixtures")]

use litchi_core::Position;
use litchi_doc::body_text::{
    BreakKind, CharacterValue, FieldInsert, ParagraphValue, Refusal, StoryParagraph,
};
use litchi_doc::parts::pap::Justification;
use litchi_doc::{Commit, HeaderFooterType as Kind, Package};

const FIXTURES: [&str; 9] = [
    "NoHeadFoot.doc",
    "HeaderFooterUnicode.doc",
    "DiffFirstPageHeadFoot.doc",
    "3endnotes.doc",
    "footnote.doc",
    "hyperlink.doc",
    "watermark.doc",
    "first-header-footer.doc",
    "trigonometric_ratios.doc",
];

fn open(name: &str) -> Package {
    let path = format!(
        "{}/../../test-data/ole/doc/{name}",
        env!("CARGO_MANIFEST_DIR")
    );
    Package::open(path).unwrap()
}

fn story<'a>(text: &'a str, field: Option<&'a FieldInsert>) -> StoryParagraph<'a> {
    let mut content = StoryParagraph::default();
    content.text = text;
    content.field = field;
    content.characters = &[CharacterValue::Bold(true), CharacterValue::Size(36)];
    content.layout = &[ParagraphValue::Alignment(Justification::Center)];
    content
}

/// Everything outside the headers and footers.
fn others(package: &Package) -> Vec<String> {
    let doc = package.document();
    let mut out = Vec::new();
    while let Some(p) = doc.body_paragraph(Position::new(out.len())).unwrap() {
        out.push(format!("{:?} {:?}", p.text().unwrap(), p.properties()));
    }
    for i in 0..doc.footnote_count() {
        out.push(format!(
            "{:?}",
            doc.footnote(Position::new(i)).unwrap().unwrap().text()
        ));
    }
    for i in 0..doc.endnote_count() {
        out.push(format!(
            "{:?}",
            doc.endnote(Position::new(i)).unwrap().unwrap().text()
        ));
    }
    for i in 0..doc.comment_count() {
        out.push(format!(
            "{:?}",
            doc.comment(Position::new(i)).unwrap().unwrap().text
        ));
    }
    for b in doc.bookmarks().unwrap() {
        out.push(format!("{} {}..{}", b.name, b.start, b.end));
    }
    for b in doc.text_boxes() {
        out.push(format!("{:?}", b.text));
    }
    out
}

fn bytes(package: &Package) -> Vec<u8> {
    let mut out = std::io::Cursor::new(Vec::new());
    package.write_to(&mut out).unwrap();
    out.into_inner()
}

fn same(left: &[String], right: &[String], name: &str) {
    for (left, right) in left.iter().zip(right) {
        assert_eq!(left, right, "{name}");
    }
    assert_eq!(left.len(), right.len(), "{name}");
}

fn undone(commit: &Commit, before: &Package) {
    let restored = commit
        .package()
        .apply(&commit.patch().inverse())
        .unwrap()
        .into_package();
    assert_eq!(bytes(&restored), bytes(before));
}

#[test]
fn a_header_of_every_kind_is_added_and_removed() {
    let page = FieldInsert::new(" PAGE ", "1");
    for name in FIXTURES {
        let package = open(name);
        let slots = package.document().header_footer_slots();
        for kind in Kind::all_types() {
            let section = Position::new(0);
            let taken = slots
                .iter()
                .any(|s| s.section() == section && s.kind() == *kind && !s.is_empty());
            let mut edit = package.edit().unwrap();
            let result =
                edit.add_header_footer(section, *kind, &story("Vertraulich – ", Some(&page)));
            if taken {
                assert!(result.is_err(), "{name} {kind:?}");
                continue;
            }
            result.unwrap();
            let commit = edit.commit().unwrap();
            undone(&commit, &package);
            let added = commit.into_package();
            let doc = added.document();
            let header = doc.section_header_footer(section, *kind).unwrap().unwrap();
            let first = &header.paragraphs[0];
            assert!(first.text().unwrap().contains("Vertraulich – "), "{name}");
            assert_eq!(
                first.properties().alignment_in_text_direction(),
                Justification::Center
            );
            assert!(
                first
                    .iter_runs()
                    .all(|run| run.bold() == Some(true) && run.font_size() == Some(36))
            );
            same(&others(&added), &others(&package), name);
            assert_eq!(
                doc.headers_footers().unwrap().len(),
                package.document().headers_footers().unwrap().len() + 1
            );
            let field = doc
                .fields()
                .unwrap()
                .into_iter()
                .find(|f| f.instruction == " PAGE " && f.result.as_deref() == Some("1"));
            assert!(field.is_some(), "{name}");
            // The section or the document shows the new kind.
            let first_page = matches!(kind, Kind::FirstPageHeader | Kind::FirstPageFooter);
            if first_page {
                assert!(doc.sections()[0].behavior.different_first_page, "{name}");
            }

            let mut edit = added.edit().unwrap();
            edit.remove_header_footer(section, *kind).unwrap();
            let commit = edit.commit().unwrap();
            undone(&commit, &added);
            let removed = commit.into_package();
            same(&others(&removed), &others(&package), name);
            assert_eq!(
                removed.document().headers_footers().unwrap().len(),
                package.document().headers_footers().unwrap().len()
            );
        }
    }
}

#[test]
fn a_header_moves_between_kinds_with_its_formatting() {
    let package = open("DiffFirstPageHeadFoot.doc");
    let section = Position::new(0);
    let read = |package: &Package, kind| {
        package
            .document()
            .section_header_footer(section, kind)
            .unwrap()
            .map(|h| {
                h.paragraphs
                    .iter()
                    .map(|p| {
                        let runs: Vec<_> = p
                            .iter_runs()
                            .map(|r| format!("{:?} {:?}", r.text().unwrap(), r.properties()))
                            .collect();
                        format!("{:?} {runs:?}", p.properties())
                    })
                    .collect::<Vec<_>>()
            })
    };
    for from in [Kind::OddPageHeader, Kind::FirstPageHeader] {
        let before = read(&package, from);
        let mut edit = package.edit().unwrap();
        edit.set_header_footer_kind(section, from, Kind::EvenPageHeader)
            .unwrap();
        let commit = edit.commit().unwrap();
        undone(&commit, &package);
        let moved = commit.into_package();
        assert_eq!(read(&moved, Kind::EvenPageHeader), before);
        assert_eq!(read(&moved, from), None);
        for kind in Kind::all_types() {
            if *kind != from && *kind != Kind::EvenPageHeader {
                assert_eq!(read(&moved, *kind), read(&package, *kind));
            }
        }
    }
    let mut edit = package.edit().unwrap();
    let error = edit
        .set_header_footer_kind(section, Kind::OddPageHeader, Kind::FirstPageHeader)
        .unwrap_err();
    assert!(matches!(
        error,
        litchi_doc::package::edit::Error::Body(litchi_doc::body_text::Error::Refused(
            Refusal::HeaderFooterExists
        ))
    ));
}

#[test]
fn fields_go_into_every_story() {
    for (name, text) in [
        ("HeaderFooterUnicode.doc", "simple header"),
        ("footnote.doc", ""),
        ("NoHeadFoot.doc", "sample"),
    ] {
        let package = open(name);
        let doc = package.document();
        let mut paragraphs = doc.paragraphs().unwrap();
        for h in doc.headers_footers().unwrap() {
            paragraphs.extend(h.paragraphs);
        }
        for i in 0..doc.footnote_count() {
            paragraphs.extend(doc.footnote(Position::new(i)).unwrap().unwrap().paragraphs);
        }
        let paragraph = paragraphs
            .iter()
            .rfind(|p| p.text().unwrap().contains(text))
            .expect(name);
        let at = paragraph.content_cp_range().unwrap().end();
        let before = doc.fields().unwrap().len();
        let mut edit = package.edit().unwrap();
        edit.insert_field(
            at,
            &FieldInsert::new(" AUTHOR ", "Ada"),
            &[CharacterValue::Italic(true)],
        )
        .unwrap();
        let commit = edit.commit().unwrap();
        undone(&commit, &package);
        let next = commit.into_package();
        let fields = next.document().fields().unwrap();
        assert_eq!(fields.len(), before + 1, "{name}");
        let field = fields.iter().find(|f| f.instruction == " AUTHOR ").unwrap();
        assert_eq!(field.result.as_deref(), Some("Ada"));
        assert!(!field.field.end_flags.locked);
    }
}

/// Headers and footers with their text.
fn headers(package: &Package) -> Vec<String> {
    package
        .document()
        .headers_footers()
        .unwrap()
        .iter()
        .map(|h| {
            let text: Vec<_> = h.paragraphs.iter().map(|p| p.text().unwrap()).collect();
            format!("{:?} {text:?}", h.header_footer_type)
        })
        .collect()
}

#[test]
fn notes_and_breaks_come_and_go() {
    for name in FIXTURES {
        let package = open(name);
        let (before, stories) = (others(&package), headers(&package));
        for endnote in [false, true] {
            let count = |package: &Package| {
                let doc = package.document();
                if endnote {
                    doc.endnote_count()
                } else {
                    doc.footnote_count()
                }
            };
            let text = |package: &Package, index| {
                let (doc, index) = (package.document(), Position::new(index));
                let note = if endnote {
                    doc.endnote(index)
                } else {
                    doc.footnote(index)
                };
                note.unwrap().unwrap().text().to_owned()
            };
            let paragraph = package
                .document()
                .body_paragraph(Position::new(0))
                .unwrap()
                .unwrap();
            let end = paragraph.content_cp_range().unwrap().end();
            let mut edit = package.edit().unwrap();
            let at = edit
                .insert_note(end, endnote, &story("First", None))
                .unwrap();
            let next = edit
                .insert_note(end + 1, endnote, &story("Zweitens – ß", None))
                .unwrap();
            assert_eq!(next, at + 1, "{name}");
            edit.insert_break(end, BreakKind::Page).unwrap();
            let commit = edit.commit().unwrap();
            undone(&commit, &package);
            let added = commit.into_package();
            assert_eq!(count(&added), count(&package) + 2, "{name}");
            assert!(text(&added, at).contains("First"), "{name}");
            assert!(text(&added, next).contains("Zweitens – ß"), "{name}");
            assert_eq!(headers(&added), stories, "{name}");
            let changed = added
                .document()
                .body_paragraph(Position::new(0))
                .unwrap()
                .unwrap();
            assert!(
                changed.text().unwrap().contains("\u{c}\u{2}\u{2}"),
                "{name}"
            );

            let mut edit = added.edit().unwrap();
            edit.remove_break(end).unwrap();
            assert!(edit.remove_break(end).is_err());
            edit.remove_note(Position::new(next), endnote).unwrap();
            edit.remove_note(Position::new(at), endnote).unwrap();
            let commit = edit.commit().unwrap();
            undone(&commit, &added);
            let removed = commit.into_package();
            same(&others(&removed), &before, name);
            assert_eq!(headers(&removed), stories, "{name}");
            let mut edit = removed.edit().unwrap();
            assert!(
                edit.remove_note(Position::new(count(&package)), endnote)
                    .is_err()
            );
        }
    }
}

/// A field that gets its first result says that it has a separator, and an
/// empty result leaves a field without one alone.
#[test]
fn a_first_result_adds_the_separator() {
    let package = open("../../govdocs1/doc/168065.doc");
    let start = package.document().fields().unwrap()[0].field.start_cp;
    let mut edit = package.edit().unwrap();
    edit.set_field(start, None, Some("")).unwrap();
    assert_eq!(
        bytes(&edit.commit().unwrap().into_package()),
        bytes(&package)
    );

    let mut edit = package.edit().unwrap();
    edit.set_field(start, None, Some("7")).unwrap();
    let commit = edit.commit().unwrap();
    undone(&commit, &package);
    let next = commit.into_package();
    let field = &next.document().fields().unwrap()[0];
    assert_eq!(field.result.as_deref(), Some("7"));
    assert!(field.field.has_separator && field.field.end_flags.has_separator);
}

/// The mark that ends a section stays its last character when text goes to
/// the first position of the next one.
#[test]
fn a_section_begins_with_the_text_added_there() {
    let bounds = |package: &Package| -> Vec<(u32, u32)> {
        let doc = package.document();
        doc.sections()
            .iter()
            .map(|s| (s.start_cp, s.end_cp))
            .collect()
    };
    for name in ["watermark.doc", "../../govdocs1/doc/168065.doc"] {
        let package = open(name);
        let mut expected = bounds(&package);
        let at = expected[1].0;
        let mut edit = package.edit().unwrap();
        edit.insert_field(at, &FieldInsert::new("PAGE", "1"), &[])
            .unwrap();
        let commit = edit.commit().unwrap();
        undone(&commit, &package);
        let added = "\u{13}PAGE\u{14}1\u{15}".len() as u32;
        for (index, (start, end)) in expected.iter_mut().enumerate().skip(1) {
            *start += if index > 1 { added } else { 0 };
            *end += added;
        }
        assert_eq!(bounds(&commit.into_package()), expected, "{name}");
    }
}
