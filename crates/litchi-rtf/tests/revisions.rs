mod repair_support;

mod support;

use litchi_rtf::raw::Tree;
use litchi_rtf::{Revision, RevisionAuthor, RevisionType, write::Writer};
use std::borrow::Cow;
use std::fs;

fn write(document: &Tree<'_>) -> Vec<u8> {
    let mut output = Vec::new();
    Writer::new(&mut output).write_document(document).unwrap();
    output
}

#[test]
fn mixed_unicode_revisions_preserve_visible_and_deleted_semantics() {
    let rtf = concat!(
        r#"{\rtf1\ansi{\*\revtbl {Unused;}{Ada \u20320?;}}"#,
        r#"A{\deleted\revauthdel1\revdttmdel12 old \u20320?}B"#,
        r#"{\revised\revauth1\revdttm13 new \u20320?}C}"#,
    );
    let document = Tree::parse(rtf, litchi_rtf::read::OpenOptions::default()).unwrap();

    assert_eq!(document.text(), "ABnew 你C");
    assert_eq!(
        document
            .revision_authors()
            .iter()
            .map(|author| author.name.as_ref())
            .collect::<Vec<_>>(),
        ["Unused", "Ada 你"]
    );
    assert_eq!(document.revisions().len(), 2);

    let deletion = document
        .revisions()
        .iter()
        .find(|revision| revision.revision_type == RevisionType::Deletion)
        .unwrap();
    assert_eq!(deletion.content, "old 你");
    assert_eq!(deletion.position, 1);
    assert_eq!(deletion.range_end, deletion.position);

    let insertion = document
        .revisions()
        .iter()
        .find(|revision| revision.revision_type == RevisionType::Insertion)
        .unwrap();
    assert_eq!(insertion.content, "new 你");
    assert_eq!(
        document.text().get(insertion.position..insertion.range_end),
        Some(insertion.content.as_ref())
    );

    let output = write(&document);
    let reparsed = Tree::parse_bytes(&output, litchi_rtf::read::OpenOptions::default())
        .unwrap_or_else(|error| {
            panic!(
                "failed to parse writer output: {error}\n{}",
                String::from_utf8_lossy(&output)
            )
        });
    assert_eq!(reparsed.text(), document.text());
    assert_eq!(
        &reparsed.revision_authors()[1..],
        document.revision_authors()
    );
    let mut expected = document.revisions().to_vec();
    for revision in &mut expected {
        revision.id += 1;
    }
    assert_eq!(reparsed.revision_authors()[0].name, "Unknown");
    assert_eq!(reparsed.revisions(), expected);
}

#[test]
fn mutation_uses_utf8_boundaries_and_explicit_author_table() {
    let mut document = Tree::parse(
        r"{\rtf1\ansi A\u20320?B}",
        litchi_rtf::read::OpenOptions::default(),
    )
    .unwrap();
    document
        .push_revision_author(RevisionAuthor::new(Cow::Borrowed("Ada")).unwrap())
        .unwrap();
    document
        .push_revision(Revision {
            revision_type: RevisionType::Insertion,
            author: Cow::Borrowed("Ada"),
            date: Some(Cow::Borrowed("12")),
            id: 0,
            content: Cow::Borrowed("你"),
            position: 1,
            range_end: 4,
        })
        .unwrap();
    document
        .push_revision(Revision {
            revision_type: RevisionType::Deletion,
            author: Cow::Borrowed("Ada"),
            date: Some(Cow::Borrowed("13")),
            id: 0,
            content: Cow::Borrowed("旧"),
            position: 4,
            range_end: 4,
        })
        .unwrap();

    assert!(
        document
            .push_revision(Revision {
                revision_type: RevisionType::Deletion,
                author: Cow::Borrowed("Ada"),
                date: Some(Cow::Borrowed("14")),
                id: 0,
                content: Cow::Borrowed("x"),
                position: 2,
                range_end: 2,
            })
            .is_err()
    );
    assert!(document.clear_revision_authors().is_err());

    let reparsed =
        Tree::parse_bytes(&write(&document), litchi_rtf::read::OpenOptions::default()).unwrap();
    assert_eq!(reparsed.text(), "A你B");
    let mut expected = document.revisions().to_vec();
    for revision in &mut expected {
        revision.id += 1;
    }
    assert_eq!(reparsed.revision_authors()[0].name, "Unknown");
    assert_eq!(reparsed.revisions(), expected);
}

#[test]
fn malformed_revision_grammar_is_rejected() {
    let cases = [
        r"{\rtf1{\*\revtbl{A;}}{\*\revtbl{B;}}}",
        r"{\rtf1{\*\revtbl{A{\field x};}}}",
        r"{\rtf1{\*\revtbl{A;}}{\revised\deleted\revauth0\revdttm1 x}}",
        r"{\rtf1{\*\revtbl{A;}}\revauth0 x}",
        r"{\rtf1{\*\revtbl{A;}}{\revised\revauthdel0\revdttm1 x}}",
        r"{\rtf1{\*\revtbl{A;}}{\revised\revauth0\revdttm1{\field x}}}",
        r"{\rtf1{\*\revtbl{A;}}{\deleted\revauthdel0\revdttmdel1\bin3 abc}}",
    ];
    for rtf in cases {
        assert!(
            Tree::parse(rtf, litchi_rtf::read::OpenOptions::default()).is_err(),
            "accepted malformed {rtf}"
        );
    }
}

#[test]
fn handles_bundled_libreoffice_revision_fixtures() {
    const FIXTURES: &[&str] = &[
        "sw/qa/extras/rtfexport/data/redline-insdel.rtf",
        "sw/qa/extras/rtfexport/data/text-change-tracking.rtf",
        "sw/qa/extras/rtfexport/data/redline.rtf",
        "sw/qa/extras/rtfexport/data/fdo55504-1-min.rtf",
        "sw/qa/extras/rtfimport/data/tdf167710.rtf",
    ];
    let root = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/libreoffice-core"
    );
    for fixture in FIXTURES {
        let bytes = fs::read(format!("{root}/{fixture}")).unwrap();
        if *fixture == "sw/qa/extras/rtfexport/data/FWDP90_min.rtf" {
            assert!(matches!(
                Tree::parse_bytes(&bytes, litchi_rtf::read::OpenOptions::default()),
                Err(litchi_rtf::Error::MalformedDocument(message))
                    if message.contains("trailing non-whitespace")
            ));
            continue;
        }
        let document = Tree::parse_bytes(&bytes, litchi_rtf::read::OpenOptions::default())
            .unwrap_or_else(|error| panic!("failed to parse {fixture}: {error}"));
        assert!(
            !document.revision_authors().is_empty(),
            "fixture has no revision authors: {fixture}"
        );
    }

    let malformed = fs::read(format!("{root}/sw/qa/extras/rtfexport/data/FWDP90_min.rtf")).unwrap();
    // FWDP90_min.rtf has one extra closing brace after the root group. Keep
    // the vendored bytes untouched.
    // Word and LibreOffice stop reading at the root group's closing brace,
    // so the trailing content is ignored and recorded.
    let full = Tree::parse_bytes(&malformed, litchi_rtf::read::OpenOptions::default())
        .unwrap_or_else(|error| panic!("failed to parse FWDP90_min.rtf: {error}"));
    assert_eq!(
        full.tolerance_report()
            .iter()
            .map(|tolerated| tolerated.defect)
            .collect::<Vec<_>>(),
        vec![litchi_rtf::leniency::Defect::Syntax(
            litchi_rtf::leniency::SyntaxDefect::TrailingContentAfterRoot
        )],
        "expected the trailing content of FWDP90_min.rtf to be ignored and recorded"
    );
    let prefix = support::first_balanced_rtf_root_prefix(&malformed)
        .expect("FWDP90_min.rtf should have a balanced first root group");
    let document = Tree::parse_bytes(prefix, litchi_rtf::read::OpenOptions::default())
        .unwrap_or_else(|error| panic!("failed to parse FWDP90_min.rtf root: {error}"));
    assert!(
        !document.revision_authors().is_empty(),
        "fixture has no revision authors: FWDP90_min.rtf"
    );
}

#[test]
fn revisions_without_a_listed_author_or_text_are_kept() {
    use litchi_rtf::leniency::ReviewDefect;

    for (source, defect) in [
        (
            r"{\rtf1{\revised\revauth0\revdttm1 x}}",
            litchi_rtf::leniency::Defect::from(ReviewDefect::UnattributedRevision),
        ),
        (
            r"{\rtf1{\*\revtbl{A;}}{\revised\revauth0\revdttm1}}",
            litchi_rtf::leniency::Defect::from(ReviewDefect::RevisionWithoutText),
        ),
    ] {
        repair_support::assert_repaired(source, defect);
    }
}

#[test]
fn canonical_writer_offsets_revision_authors_once_including_structural_marks() {
    let source=Tree::parse(r"{\rtf1\ansi{\*\revtbl{Ada;}{Bob;}}\pard\prauth0\prdate12 A{\revised\revauth0 B}{\deleted\revauthdel1 C}\par}", Default::default()).unwrap();
    let mut output = write(&source);
    for _ in 0..2 {
        let text = String::from_utf8_lossy(&output);
        assert!(text.contains(r"\revtbl{Unknown;}{Ada;}{Bob;}"), "{text}");
        assert!(text.contains(r"\prauth1"), "{text}");
        let reopened = Tree::parse_bytes(&output, Default::default()).unwrap();
        let names: Vec<_> = reopened
            .revisions()
            .iter()
            .map(|r| (r.id, r.author.as_ref()))
            .collect();
        assert_eq!(names, [(1, "Ada"), (2, "Bob")]);
        output = write(&reopened);
    }
}

#[test]
fn replacing_visible_story_text_preserves_the_original_deletion_bytes() {
    use litchi_rtf::{
        HeaderFooterType, Package, edit::HeaderFooterParagraph, review::DeletionStory,
    };
    let deletion = r"{\deleted\revauthdel1\revdttmdel132500111 Old{\b \u945?}\tab end}";
    let input = format!(
        r"{{\rtf1\ansi{{\*\revtbl{{Unknown;}}{{Ada;}}}}{{\header A{deletion}B}}Body{{\footnote C{deletion}D}}{{\*\atnid A}}{{\*\atnauthor Ada}}\chatn{{\*\annotation E{deletion}F}}}}"
    );
    let p = Package::from_bytes(input.as_bytes()).unwrap();
    assert_eq!(p.to_bytes().unwrap(), input.as_bytes());
    assert_eq!(p.sections()[0].headers_footers[0].text(), "AB");
    assert_eq!(p.notes()[0].content, "CD");
    assert_eq!(p.annotations()[0].text, "EF");
    for story in [
        DeletionStory::HeaderFooter(0, 0),
        DeletionStory::Note(0),
        DeletionStory::Comment(0),
    ] {
        let runs = p.story_deletions(story);
        assert_eq!(
            runs.iter().map(|run| &*run.text).collect::<String>(),
            "Oldα\tend"
        );
        assert!(runs.iter().all(|run| run.position == 1));
        assert!(
            runs.iter()
                .any(|r| r.text == "α" && r.formatting().is_some_and(|f| f.bold))
        );
    }
    let mut edit = p.edit();
    edit.set_header_footer_text(
        HeaderFooterParagraph::new(0, HeaderFooterType::Header, 0),
        "Top",
    )
    .unwrap();
    edit.set_note_text(0, "Note").unwrap();
    edit.set_annotation_text(0, "Comment").unwrap();
    let changed = edit.commit().unwrap();
    let saved = changed.package().to_bytes().unwrap();
    assert_eq!(String::from_utf8_lossy(&saved).matches(deletion).count(), 3);
    let after = Package::from_bytes(&saved).unwrap();
    assert_eq!(after.sections()[0].headers_footers[0].text(), "Top");
    assert_eq!(after.notes()[0].content, "Note");
    assert_eq!(after.annotations()[0].text, "Comment");
}

#[test]
fn floating_boxes_have_their_own_revision_scope() {
    let input = concat!(
        r"{\rtf1 A{\deleted{\shp{\*\shpinst{\sp{\sn shapeType}{\sv 202}}",
        r"{\shptxt Start{\deleted Old}Box}}}}",
        r"{\deleted{\*\do\dptxbx{\dptxbxtext Legacy{\mvf Removed}Box}}}B}",
    );
    let file = litchi_rtf::Package::from_bytes(input.as_bytes()).unwrap();
    assert_eq!(file.shapes()[0].text, "StartBox");
    assert_eq!(file.raw().legacy_text_boxes()[0].text, "LegacyBox");
    assert_eq!(file.to_bytes().unwrap(), input.as_bytes());
}

#[test]
fn removing_a_field_or_note_reference_leaves_no_live_object() {
    let input = br#"{\rtf1 A{\deleted{\field{\*\fldinst HYPERLINK "http://example.org"}{\fldrslt Gone}}}{\deleted{\footnote Old}}B}"#;
    let file = litchi_rtf::Package::from_bytes(input).unwrap();
    assert_eq!(file.text(), "AB");
    assert!(file.notes().is_empty());
    assert!(file.fields().is_empty());
    assert_eq!(file.revisions()[0].content, "Gone");
    assert_eq!(file.to_bytes().unwrap(), input);
}

#[test]
fn word_deletion_markers_end_at_the_group_boundary() {
    let story = r"A{\deleted0 one}B{\deleted two\deleted0 three}C{\deleted four{\deleted0 five}six}D{\mvf seven\mvf0 eight}E{\deldttm12 nine}F";
    let input = format!(r"{{\rtf1\ansi{{\header {story}}}{story}{{\footnote {story}}}}}");
    let p = litchi_rtf::Package::from_bytes(input.as_bytes()).unwrap();
    assert_eq!(p.text(), "ABCDEnineF");
    assert_eq!(p.sections()[0].headers_footers[0].text(), p.text());
    assert_eq!(p.notes()[0].content, p.text());
    assert_eq!(p.to_bytes().unwrap(), input.as_bytes());
}

#[test]
fn remeasure_deletion_positions_after_replacing_visible_cell_and_note_text() {
    use litchi_rtf::{Package, TableCellPath};
    let input = br"{\rtf1 A{\footnote{\chftn One}{\deleted Old}{Two}}\par\trowd\cellx2000\pard\intbl A{\deleted Former}B\cell\row}";
    let mut p = Package::from_bytes(input).unwrap();
    for visible in ["Longer text", "X", "AB"] {
        let mut edit = p.edit();
        edit.set_table_cell_text(TableCellPath::outer(0, 0, 0), visible)
            .unwrap();
        edit.set_note_text(0, visible).unwrap();
        p = edit.commit().unwrap().package().clone();
        assert_eq!(p.notes()[0].content, visible);
        assert_eq!(p.tables()[0].rows()[0].cells()[0].text(), visible);
        let bytes = p.to_bytes().unwrap();
        let saved = std::str::from_utf8(&bytes).unwrap();
        for group in [r"{\deleted Old}", r"{\deleted Former}", r"\chftn"] {
            assert!(saved.contains(group), "{saved}");
        }
    }
}

#[test]
fn an_adjacent_insertion_does_not_flatten_other_review_history() {
    let original = br"{\rtf1\ansi{\*\revtbl{Unknown;}{Ada;}}{\header H{\deleted Earlier}I}Body{\footnote A{\deleted Old}{\revised\revauth1\revdttm132500111 B}\pard C}}";
    let source = litchi_rtf::Package::from_bytes(original).unwrap();
    let mut edit = source.edit();
    edit.set_note_text(0, "Changed").unwrap();
    let committed = edit.commit().unwrap();
    assert_eq!(committed.package().notes()[0].content, "Changed");
    let bytes = committed.package().to_bytes().unwrap();
    let saved = std::str::from_utf8(&bytes).unwrap();
    assert!(saved.contains(r"{\header H{\deleted Earlier}I}"), "{saved}");
    assert!(saved.contains(r"{\deleted Old}"), "{saved}");
}

#[test]
fn a_story_that_needs_rewriting_cannot_erase_a_different_deletion() {
    let bytes = br"{\rtf1\ansi{\header H{\deleted Earlier}I}Body{\footnote A\qc B}}";
    let source = litchi_rtf::Package::from_bytes(bytes).unwrap();
    let mut edit = source.edit();
    edit.set_note_text(0, "Changed").unwrap();
    let Err(error) = edit.commit() else {
        panic!("unexpected story rewrite")
    };
    assert!(error.to_string().contains("tracked deletions"), "{error}");
    assert_eq!(source.to_bytes().unwrap(), bytes);
}
