use litchi_rtf::raw::Tree;
use litchi_rtf::{Annotation, NavigationEntry, write::Writer};
use std::borrow::Cow;

#[test]
fn parses_full_comment_metadata_range_unicode_and_hidden_body() {
    let source = r"{\rtf1\ansi A{\*\atrfstart 7}\u20320?{\*\atrfend 7}{\*\atnid AM}{\*\atnauthor Ada \u20320?}\chatn{\*\annotation{\*\atnref 7}{\*\atndate -12}{\*\atnparent root}{\*\atnicn 2}{\*\atntime 42}Review \u-10179?\u-8704?}Z}";
    let document = Tree::parse(source, litchi_rtf::read::OpenOptions::default()).unwrap();
    assert_eq!(document.text(), "A你Z");
    let annotation = &document.annotations()[0];
    assert!(annotation.has_reference);
    assert_eq!(annotation.id, 7);
    assert_eq!(annotation.position, 1);
    assert_eq!(annotation.range_end, "A你".len());
    assert_eq!(annotation.author, "Ada 你");
    assert_eq!(annotation.initials, "AM");
    assert_eq!(annotation.date.as_deref(), Some("-12"));
    assert_eq!(annotation.parent_id.as_deref(), Some("root"));
    assert_eq!(annotation.icon.as_deref(), Some("2"));
    assert_eq!(annotation.time.as_deref(), Some("42"));
    assert_eq!(annotation.text, "Review 😀");
}

#[test]
fn parses_bundled_libreoffice_comment_fixtures() {
    let root = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/libreoffice-core/sw/qa/extras/rtfexport/data");
    if !root.exists() {
        return;
    }
    for fixture in [
        "text-with-comment.rtf",
        "tdf136445-1-min.rtf",
        "fdo38244.rtf",
        "tdf94377.rtf",
        "fdo63428.rtf",
    ] {
        let source = std::fs::read_to_string(root.join(fixture)).unwrap();
        let document = Tree::parse(&source, litchi_rtf::read::OpenOptions::default())
            .unwrap_or_else(|error| panic!("failed to parse {fixture}: {error}"));
        assert!(!document.annotations().is_empty(), "{fixture}");
    }
}

#[test]
fn point_and_range_comments_round_trip_without_visible_text_duplication() {
    let source = r"{\rtf1 A{\*\atnid }{\*\atnauthor Point}\chatn{\*\annotation point}B{\*\atrfstart 9}\u20320?{\*\atrfend 9}{\*\atnid R}{\*\atnauthor Range}\chatn{\*\annotation{\*\atnref 9}range}C}";
    let document = Tree::parse(source, litchi_rtf::read::OpenOptions::default()).unwrap();
    assert!(!document.annotations()[0].has_reference);
    let mut output = Vec::new();
    Writer::new(&mut output).write_document(&document).unwrap();
    let output = String::from_utf8(output).unwrap();
    let reparsed = Tree::parse(&output, litchi_rtf::read::OpenOptions::default()).unwrap();
    assert_eq!(reparsed.text(), document.text());
    assert_eq!(reparsed.annotations(), document.annotations());
}

#[test]
fn typed_mutation_validates_positions_identity_and_coexists_with_navigation_marks() {
    let mut document = Tree::parse(
        r"{\rtf1 Body{\tc\v Heading}}",
        litchi_rtf::read::OpenOptions::default(),
    )
    .unwrap();
    assert!(matches!(
        document.navigation_entries()[0],
        NavigationEntry::TableOfContents(_)
    ));
    let mut annotation = Annotation::comment(4, Cow::Borrowed("Ada"), Cow::Borrowed("Review"));
    annotation.position = 0;
    annotation.range_end = 4;
    document.push_annotation(annotation.clone()).unwrap();
    assert!(document.push_annotation(annotation).is_err());
    document.clear_annotations();
    assert!(document.annotations().is_empty());
}

#[test]
fn rejects_conflicts_orphans_active_data_and_invalid_metadata() {
    for source in [
        r"{\rtf1{\*\atrfstart nope}x}",
        r"{\rtf1{\*\atrfend 1}x}",
        r"{\rtf1{\*\atrfstart 1}{\*\atrfstart 1}x}",
        r"{\rtf1{\*\atrfstart 1}x}",
        r"{\rtf1{\*\atnauthor A}{\*\atnauthor B}\chatn{\*\annotation x}}",
        r"{\rtf1{\*\atnauthor A}{\*\atnid X}{\*\annotation x}}",
        r"{\rtf1\chatn{\*\annotation{\*\atnref nope}x}}",
        r"{\rtf1\chatn{\*\annotation{\*\atndate 1}{\*\atndate 2}x}}",
        r"{\rtf1\chatn{\*\annotation{\field danger}}}",
        r"{\rtf1\chatn{\*\annotation{\object danger}}}",
        "{\\rtf1\\chatn{\\*\\annotation\\bin4 abcd}}",
    ] {
        assert!(
            Tree::parse(source, litchi_rtf::read::OpenOptions::default()).is_err(),
            "{source}"
        );
    }
}
#[test]
fn annotation_baseline_controls_fail_closed() {
    for source in [
        r#"{\rtf1{\chatn{\*\annotation\super One\nosupersub Two}}}"#,
        r#"{\rtf1{\chatn{\*\annotation\up2 One\dn2 Two}}}"#,
        r#"{\rtf1{\chatn{\*\annotation\aup2 One\aup4 Two}}}"#,
        r#"{\rtf1{\chatn{\*\annotation\adn2 One\adn4 Two}}}"#,
    ] {
        assert!(
            Tree::parse(source, litchi_rtf::read::OpenOptions::default()).is_err(),
            "annotation baseline controls must be rejected"
        );
    }
}

/// Each parsed annotation as (author, initials, text), or the error.
fn pending_metadata(source: &str) -> Result<Vec<(String, String, String)>, String> {
    match Tree::parse(source, litchi_rtf::read::OpenOptions::default()) {
        Ok(document) => Ok(document
            .annotations()
            .iter()
            .map(|annotation| {
                (
                    annotation.author.to_string(),
                    annotation.initials.to_string(),
                    annotation.text.to_string(),
                )
            })
            .collect()),
        Err(litchi_rtf::Error::MalformedDocument(message)) => Err(message),
        Err(other) => Err(format!("{other:?}")),
    }
}

type ExpectedAnnotations<'a> = Result<&'a [(&'a str, &'a str, &'a str)], &'a str>;

#[track_caller]
fn assert_pending_metadata(source: &str, expected: ExpectedAnnotations<'_>) {
    let actual = pending_metadata(source);
    let actual: Result<Vec<(&str, &str, &str)>, &str> = actual
        .as_ref()
        .map(|annotations| {
            annotations
                .iter()
                .map(|(author, initials, text)| (author.as_str(), initials.as_str(), text.as_str()))
                .collect()
        })
        .map_err(String::as_str);
    assert_eq!(
        actual.as_deref().map_err(|message| *message),
        expected,
        "{source}"
    );
}

#[test]
fn pending_annotation_metadata_attaches_to_the_next_annotation_in_any_order() {
    assert_pending_metadata(
        r"{\rtf1{\*\atnauthor A}{\*\atnid I}\chatn{\*\annotation x}}",
        Ok(&[("A", "I", "x")]),
    );
    assert_pending_metadata(
        r"{\rtf1\chatn{\*\atnid I}{\*\atnauthor A}{\*\annotation x}}",
        Ok(&[("A", "I", "x")]),
    );
    assert_pending_metadata(
        r"{\rtf1{\*\atnid I}\chatn{\*\atnauthor A}{\*\annotation x}}",
        Ok(&[("A", "I", "x")]),
    );
    assert_pending_metadata(r"{\rtf1\chatn{\*\annotation x}}", Ok(&[("", "", "x")]));
    assert_pending_metadata(
        r"{\rtf1{\*\atnauthor A}\chatn{\*\annotation x}\chatn{\*\annotation y}}",
        Ok(&[("A", "", "x"), ("", "", "y")]),
    );
    assert_pending_metadata(
        r"{\rtf1{\*\atnauthor A}\chatn{\*\annotation x}{\*\atnauthor B}{\*\atnid J}\chatn{\*\annotation y}}",
        Ok(&[("A", "", "x"), ("B", "J", "y")]),
    );
    assert_pending_metadata(
        r"{\rtf1\chatn{\*\annotation x}{\*\atnid J}\chatn{\*\annotation y}}",
        Ok(&[("", "", "x"), ("", "J", "y")]),
    );
    assert_pending_metadata(
        r"{\rtf1{\*\atnauthor}\chatn{\*\annotation x}}",
        Ok(&[("", "", "x")]),
    );
}

#[test]
fn pending_annotation_metadata_refuses_repeats_missing_markers_and_orphans() {
    assert_pending_metadata(
        r"{\rtf1{\*\atnauthor A}{\*\atnauthor B}\chatn{\*\annotation x}}",
        Err("duplicate pending RTF annotation author"),
    );
    assert_pending_metadata(
        r"{\rtf1{\*\atnid I}{\*\atnid J}\chatn{\*\annotation x}}",
        Err("duplicate pending RTF annotation initials"),
    );
    assert_pending_metadata(
        r"{\rtf1\chatn\chatn{\*\annotation x}}",
        Err("duplicate pending RTF annotation marker"),
    );
    assert_pending_metadata(
        r"{\rtf1 a\chatn b\chatn{\*\annotation x}}",
        Err("duplicate pending RTF annotation marker"),
    );
    assert_pending_metadata(
        r"{\rtf1{\*\annotation x}}",
        Err("RTF annotation destination requires a preceding chatn marker"),
    );
    assert_pending_metadata(
        r"{\rtf1{\*\atnauthor A}{\*\annotation x}}",
        Err("RTF annotation destination requires a preceding chatn marker"),
    );
    assert_pending_metadata(
        r"{\rtf1\chatn{\*\annotation x}{\*\annotation y}}",
        Err("RTF annotation destination requires a preceding chatn marker"),
    );
    assert_pending_metadata(
        r"{\rtf1{\*\atnauthor A}x}",
        Err("RTF document contains orphan annotation metadata"),
    );
    assert_pending_metadata(
        r"{\rtf1{\*\atnid I}x}",
        Err("RTF document contains orphan annotation metadata"),
    );
    assert_pending_metadata(
        r"{\rtf1 x\chatn}",
        Err("RTF document contains orphan annotation metadata"),
    );
    assert_pending_metadata(
        r"{\rtf1\chatn{\*\annotation x}{\*\atnauthor B}}",
        Err("RTF document contains orphan annotation metadata"),
    );
    assert_pending_metadata(
        r"{\rtf1\chatn{\*\annotation x}{\*\atnid J}}",
        Err("RTF document contains orphan annotation metadata"),
    );
    assert_pending_metadata(
        r"{\rtf1\chatn{\*\annotation x}\chatn}",
        Err("RTF document contains orphan annotation metadata"),
    );
    assert_pending_metadata(
        r"{\rtf1{\*\atnauthor A}\chatn{\*\annotation x}{\*\atnauthor B}{\*\atnauthor C}}",
        Err("duplicate pending RTF annotation author"),
    );
    assert_pending_metadata(
        r"{\rtf1{\*\atnauthor}{\*\atnauthor B}\chatn{\*\annotation x}}",
        Err("duplicate pending RTF annotation author"),
    );
    assert_pending_metadata(
        r"{\rtf1{\*\atnauthor}x}",
        Err("RTF document contains orphan annotation metadata"),
    );
    assert_pending_metadata(
        r"{\rtf1{\*\atnauthor A}{\*\atnauthor B}x\chatn}",
        Err("duplicate pending RTF annotation author"),
    );
    assert_pending_metadata(
        r"{\rtf1\chatn{\*\atnid I}{\*\atnid J}}",
        Err("duplicate pending RTF annotation initials"),
    );
}

#[test]
fn comment_font_and_unicode_fallback_are_scoped() {
    let input = r"{\rtf1\ansi\ansicpg1252\deff0{\fonttbl{\f0\fcharset0 Arial;}{\f1\fcharset177 Arial;}{\f2\fcharset204 Arial;}}\pard A\chatn{\*\annotation {\f1 \'f9\'ec{\f2 \'c0}\'e5\'ed}{\uc0\u945}\'e9}\u946?}";
    let doc = Tree::parse(input, litchi_rtf::read::OpenOptions::default()).unwrap();
    assert_eq!(doc.annotations()[0].text, "שלАוםαé");
    assert_eq!(doc.text(), "Aβ");
}

#[test]
fn unicode_and_the_rest_of_its_token_use_the_same_font_in_every_story() {
    for (charset, encoded, expected) in [
        (238, r"\'c8esk\'fd", "Český"),
        (204, r"\'cf\'f0\'e8\'e2\'e5\'f2", "Привет"),
        (128, r"\'93\'8c\'8b\'9e", "東京"),
        (134, r"\'d6\'d0\'ce\'c4\'b2\'e2\'ca\'d4", "中文测试"),
        (177, r"\'f9\'ec\'e5\'ed", "שלום"),
    ] {
        for prefix in [
            r"\uc1\u937\'3f",
            r"\uc1\u937?",
            r"\uc2\u937??",
            r"\uc0\u937",
        ] {
            let run = format!(r"{{\f1{prefix}{encoded}}}");
            let src = format!(
                r"{{\rtf1\ansi\ansicpg1252\deff0{{\fonttbl{{\f0\fcharset0 Latin;}}{{\f1\fcharset{charset} Foreign;}}}}\sectd{{\header\pard {run}\par}}\pard {run}{{\super\chftn{{\footnote\pard {run}}}}}\chatn{{\*\annotation {run}}}\par}}"
            );
            let doc = litchi_rtf::Package::from_bytes(src.as_bytes()).unwrap();
            let want = format!("Ω{expected}");
            assert_eq!(doc.annotations()[0].text, want);
            assert_eq!(doc.text().trim_end(), want);
            assert_eq!(doc.notes()[0].content, want);
            assert_eq!(doc.sections()[0].headers_footers[0].text(), want);
        }
    }
}
