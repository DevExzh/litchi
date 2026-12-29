use litchi_rtf::raw::Tree;
use litchi_rtf::{DocumentInfo, metadata::Timestamp, write::Writer};
use std::borrow::Cow;
use std::fs;

fn write(document: &Tree<'_>) -> Vec<u8> {
    let mut output = Vec::new();
    Writer::new(&mut output).write_document(document).unwrap();
    output
}

#[test]
fn parses_complete_typed_info_and_round_trips_without_body_leakage() {
    let document = Tree::parse(concat!(
        r#"{\rtf1{\info{\title Title}{\subject Subject}{\author Ada}{\manager Grace}"#,
        r#"{\company Example}{\operator Linus}{\category Test}{\keywords one;two}"#,
        r#"{\comment Summary}{\doccomm Document note}{\hlinkbase https://example.test/base/}"#,
        r#"{\creatim\yr2024\mo2\dy29\hr23\min59\sec58}{\revtim\yr2025\mo7}"#,
        r#"{\printim\yr2026\mo1\dy2}{\buptim\yr2023}"#,
        r#"\version4\vern9\edmins120\nofpages8\nofwords900\nofchars4200\nofcharsws5000\id77}Body}"#,
    ), litchi_rtf::read::OpenOptions::default())
    .unwrap();
    let info = document.info();
    assert_eq!(info.comment.as_deref(), Some("Summary"));
    assert_eq!(info.document_comment.as_deref(), Some("Document note"));
    assert_eq!(
        info.hyperlink_base.as_deref(),
        Some("https://example.test/base/")
    );
    assert_eq!(info.creation_timestamp.unwrap().day, Some(29));
    assert_eq!(info.revision_timestamp.unwrap().day, None);
    assert_eq!(info.backup_timestamp.unwrap().month, None);
    assert_eq!(info.pages, Some(8));
    assert_eq!(document.text(), "Body");

    let reparsed =
        Tree::parse_bytes(&write(&document), litchi_rtf::read::OpenOptions::default()).unwrap();
    assert_eq!(reparsed.info(), info);
    assert_eq!(reparsed.text(), "Body");
}

#[test]
fn writer_accepts_typed_and_legacy_timestamps_and_rejects_unsafe_values() {
    let mut output = Vec::new();
    let mut writer = Writer::new(&mut output);
    writer.write_document_header().unwrap();
    let mut info = DocumentInfo::new();
    info.creation_timestamp = Some(Timestamp {
        year: Some(2024),
        month: Some(2),
        day: Some(29),
        hour: None,
        minute: None,
        second: None,
    });
    info.revision_time = Some(Cow::Borrowed("2025-07-16T12:34:56"));
    writer.write_document_info(&info).unwrap();
    writer.write_str("}").unwrap();
    let parsed = Tree::parse_bytes(&output, litchi_rtf::read::OpenOptions::default()).unwrap();
    assert_eq!(parsed.info().creation_timestamp.unwrap().hour, None);
    assert_eq!(parsed.info().revision_timestamp.unwrap().minute, Some(34));

    let mut invalid = DocumentInfo::new();
    invalid.pages = Some(i32::MAX as u32 + 1);
    assert!(
        Writer::new(Vec::new())
            .write_document_info(&invalid)
            .is_err()
    );
    invalid.pages = None;
    invalid.creation_timestamp = Some(Timestamp {
        year: Some(2023),
        month: Some(2),
        day: Some(29),
        hour: None,
        minute: None,
        second: None,
    });
    assert!(
        Writer::new(Vec::new())
            .write_document_info(&invalid)
            .is_err()
    );
}

#[test]
fn rejects_ambiguous_or_malformed_known_info_metadata() {
    let cases = [
        r"{\rtf1{\info{\title A}{\title B}}}",
        r"{\rtf1{\info\nofpages-1}}",
        r"{\rtf1{\info\nofwords1\nofwords2}}",
        r"{\rtf1{\info active text}}",
        r"{\rtf1{\info}{\info}}",
    ];
    for rtf in cases {
        assert!(
            Tree::parse(rtf, litchi_rtf::read::OpenOptions::default()).is_err(),
            "accepted malformed {rtf}"
        );
    }

    let invalid_calendar = Tree::parse(
        r"{\rtf1{\info{\creatim\yr2023\mo2\dy29}{\revtim\hr24}}}",
        litchi_rtf::read::OpenOptions::default(),
    )
    .unwrap();
    assert!(
        !invalid_calendar
            .info()
            .creation_timestamp
            .unwrap()
            .is_valid()
    );
    assert!(
        !invalid_calendar
            .info()
            .revision_timestamp
            .unwrap()
            .is_valid()
    );
}

#[test]
fn parses_real_libreoffice_info_fixtures() {
    const FIXTURES: &[&str] = &[
        "sw/qa/core/data/rtf/pass/fdo80924.rtf",
        "sw/qa/extras/ooxmlexport/data/ooo39250-1-min.rtf",
        "sw/qa/extras/ooxmlexport/data/tdf154703_framePr2.rtf",
    ];
    let root = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/libreoffice-core"
    );
    for (index, fixture) in FIXTURES.iter().enumerate() {
        let bytes = fs::read(format!("{root}/{fixture}")).unwrap();
        let document = Tree::parse_bytes(&bytes, litchi_rtf::read::OpenOptions::default())
            .unwrap_or_else(|error| panic!("failed to parse {fixture}: {error}"));
        assert!(document.info().document_comment.is_some());
        if index > 0 {
            assert!(document.info().creation_timestamp.is_some());
            assert!(document.info().revision_timestamp.is_some());
        }
    }
}

#[test]
fn preserves_libreoffice_zero_timestamp_sentinels() {
    let path = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/libreoffice-core/sw/qa/extras/rtfexport/data/text-change-tracking.rtf"
    );
    let bytes = fs::read(path).unwrap();
    let document = Tree::parse_bytes(&bytes, litchi_rtf::read::OpenOptions::default()).unwrap();
    let revision = document.info().revision_timestamp.unwrap();
    let printed = document.info().print_timestamp.unwrap();

    assert_eq!(
        (revision.year, revision.month, revision.day),
        (Some(0), Some(0), Some(0))
    );
    assert_eq!(
        (printed.year, printed.month, printed.day),
        (Some(0), Some(0), Some(0))
    );
    assert!(!revision.is_valid());
    assert!(!printed.is_valid());

    let reparsed =
        Tree::parse_bytes(&write(&document), litchi_rtf::read::OpenOptions::default()).unwrap();
    assert_eq!(reparsed.info().revision_timestamp, Some(revision));
    assert_eq!(reparsed.info().print_timestamp, Some(printed));
}

#[test]
fn unicode_alternatives_cover_every_information_string_and_splice_the_wrapper() {
    use litchi_rtf::{Package, edit::InfoText};
    let members = [
        ("title", InfoText::Title),
        ("subject", InfoText::Subject),
        ("author", InfoText::Author),
        ("manager", InfoText::Manager),
        ("company", InfoText::Company),
        ("operator", InfoText::Operator),
        ("category", InfoText::Category),
        ("keywords", InfoText::Keywords),
        ("comment", InfoText::Comment),
        ("doccomm", InfoText::DocumentComment),
        ("hlinkbase", InfoText::HyperlinkBase),
    ];
    let unknown = r"{\*\extra{\upr{\title hidden}{\*\ud{\title still hidden}}}}";
    let mut source = format!(r"{{\rtf1\ansi{{\info{unknown}");
    let mut cleared = source.clone();
    cleared.push_str(r"}Body\par}");
    for (key, _) in members {
        let star = if matches!(key, "manager" | "company" | "category" | "hlinkbase") {
            r"\*"
        } else {
            ""
        };
        source.push_str(&format!(r"{{\upr{{{star}\{key} ?}}{{\*\ud\uc0{{{star}\{key} \u945 x{{\uc1\u20013 ?}}\u946 y}}}}}}"));
    }
    source.push_str(r"}Body\par}");
    let file = Package::parse(&source).unwrap();
    let info = file.info();
    for member in [
        &info.title,
        &info.subject,
        &info.author,
        &info.manager,
        &info.company,
        &info.operator,
        &info.category,
        &info.keywords,
        &info.comment,
        &info.document_comment,
        &info.hyperlink_base,
    ] {
        assert_eq!(member.as_deref(), Some("αx中βy"));
    }
    let mut edit = file.edit_info();
    for (_, key) in members {
        edit.set_text(key, None).unwrap();
    }
    assert_eq!(
        edit.commit().unwrap().package().to_bytes().unwrap(),
        cleared.as_bytes()
    );
}

#[test]
fn missing_or_broken_unicode_destinations_fall_back_without_leaking_state() {
    use litchi_rtf::{Package, edit::InfoText};
    for ud in [
        "",
        r"{\*\other{\title wrong}}",
        r"{\*\ud}",
        r"{\*\ud{\author wrong}}",
        r"{\*\ud{\title \u-10179?}}",
    ] {
        let source = format!(
            r"{{\rtf1\ansi{{\info{{\upr{{\title Fallback}}{ud}}}{{\author \u321?}}}}Body\par}}"
        );
        let file = Package::parse(&source).unwrap();
        assert_eq!(file.info().title.as_deref(), Some("Fallback"), "{ud}");
        assert_eq!(file.info().author.as_deref(), Some("Ł"));
        let mut edit = file.edit_info();
        edit.set_text(InfoText::Title, Some("New")).unwrap();
        assert_eq!(
            edit.commit().unwrap().package().to_bytes().unwrap(),
            br"{\rtf1\ansi{\info{\title New}{\author \u321?}}Body\par}"
        );
    }
}

#[test]
fn a_newer_plain_value_can_follow_a_wrapped_property() {
    use litchi_rtf::{Package, edit::InfoText};
    let file=Package::parse(r"{\rtf1{\info{\upr{\title ?}{\*\ud{\title \u321?}}}{\title New}{\*\other{\title keep}}}Body}").unwrap();
    assert_eq!(file.info().title.as_deref(), Some("New"));
    let mut edit = file.edit_info();
    edit.set_text(InfoText::Title, None).unwrap();
    assert_eq!(
        edit.commit().unwrap().package().to_bytes().unwrap(),
        br"{\rtf1{\info{\*\other{\title keep}}}Body}"
    );
}

#[test]
fn nested_alternates_keep_fallback_counts_local_and_skip_unknown_destinations() {
    use litchi_rtf::{Package, edit::InfoText};
    let source = concat!(
        r"{\rtf1\ansi{\info{\title Before {\upr{?}{\*\ud\uc0\u945}} after}",
        r"{\*\upr{\*\company ?}{\*\ud\uc0{\*\company \u321 x{\*\unknown ignored}}}}",
        r"{\upr{\author ?}{\*\ud{\author \u945?}}}{\upr{\author ?}{\*\ud{\author \u946?}}}",
        r"{\*\hidden{\upr{\author ignored}{\*\ud{\author hidden}}}}}\pard \u947?\par}"
    );
    let file = Package::parse(source).unwrap();
    assert_eq!(file.info().title.as_deref(), Some("Before α after"));
    assert_eq!(file.info().company.as_deref(), Some("Łx"));
    assert_eq!(file.info().author.as_deref(), Some("β"));
    assert_eq!(file.text(), "γ\n");
    let mut edit = file.edit_info();
    edit.set_text(InfoText::Author, Some("Z")).unwrap();
    assert_eq!(
        edit.commit().unwrap().package().to_bytes().unwrap(),
        source
            .replace(
                r"{\upr{\author ?}{\*\ud{\author \u945?}}}{\upr{\author ?}{\*\ud{\author \u946?}}}",
                r"{\author Z}"
            )
            .as_bytes()
    );
}

#[test]
fn producer_line_breaks_between_alternatives() {
    let word = include_bytes!("../../../test-data/rtf/document-info/word.rtf");
    let file = litchi_rtf::Package::from_bytes(word).unwrap();
    assert_eq!(file.info().title.as_deref(), Some("aα中😀"));
}

#[test]
fn extra_groups_around_destinations_do_not_hide_the_member_or_its_source_span() {
    use litchi_rtf::{Package, edit::InfoText};
    for (branches, expected) in [
        (
            r"{\title fallback}{\*\ud{\*\extra{\title hidden}}{\title \u945?}}",
            "α",
        ),
        (r"{{\title fallback}}{\*\ud{{\title \u945?}}}", "α"),
        (
            r"{{\*\extra{\author hidden}}{\title fallback}}{\*\ud\uc0{{\*\extra ignore}{\title \u945 x}}}",
            "αx",
        ),
        (
            r"{{\*\extra{\title hidden}}{\title fallback}}{\*\ud{\subject wrong}}",
            "fallback",
        ),
    ] {
        let source =
            format!(r"{{\rtf1{{\info{{\upr{branches}}}{{\*\extra{{\title keep}}}}}}Body}}");
        let file = Package::parse(&source).unwrap();
        assert_eq!(file.info().title.as_deref(), Some(expected), "{branches}");
        assert!(file.info().author.is_none());
        for (value, replacement) in [(None, ""), (Some("New"), r"{\title New}")] {
            let mut edit = file.edit_info();
            edit.set_text(InfoText::Title, value).unwrap();
            let expected = source.replace(&format!(r"{{\upr{branches}}}"), replacement);
            assert_eq!(
                edit.commit().unwrap().package().to_bytes().unwrap(),
                expected.as_bytes()
            );
        }
    }
}

#[test]
fn oversize_information_skips_one_complete_property_and_reports_its_offset() {
    use litchi_rtf::{Package, leniency::DestinationDefect};

    let chunk = "x".repeat(65_536);
    let duplicate = format!(r"{{\rtf1{{\info{{\title {chunk}x}}{{\title second}}}}Body}}");
    assert!(matches!(
        Package::parse(&duplicate),
        Err(litchi_rtf::Error::MalformedDocument(_))
    ));
    for (prefix, skipped) in [
        (
            String::new(),
            format!(r"{{\upr{{\title ANSI}}{{\*\ud{{\title {chunk}x}}}}}}"),
        ),
        // Split the text into groups so each token fits the decoder.
        (
            format!(r"{{\author {}}}", format!("{{{chunk}}}").repeat(15)),
            format!(r"{{\title {{{chunk}}}x}}"),
        ),
        (
            String::new(),
            format!(r"{{\title {}x}}", format!("{{{chunk}}}").repeat(16)),
        ),
    ] {
        let head = format!(r"{{\rtf1\ansi{{\info{prefix}");
        let source = format!(r"{head}{skipped}{{\subject kept}}}}Body}}");
        let file = Package::from_bytes(source.as_bytes()).unwrap();
        let info = file.info();
        assert!(info.title.is_none());
        assert_eq!(info.author.is_some(), !prefix.is_empty());
        assert_eq!(info.subject.as_deref(), Some("kept"));
        assert_eq!(file.text(), "Body");
        let [warning] = file.tolerance_report().defects() else {
            panic!("expected one skipped property");
        };
        assert_eq!(warning.defect, DestinationDefect::OversizedInfoText.into());
        assert_eq!(warning.offset, head.len() as u64);
        assert_eq!(file.to_bytes().unwrap(), source.as_bytes());
    }
}
