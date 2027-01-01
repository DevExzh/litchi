//! Word blocks whose markup cannot be expressed by adding individual runs.
use super::{BatchMode, File, blank, modify, paragraph, parts, replay, sample};
use litchi_ops::ItemResult;

const MAIN: &str = "word/document.xml";

fn body(content: &str) -> File {
    modify(&blank(), MAIN, |xml| {
        xml.replace("<w:body>", &format!("<w:body>{content}"))
    })
}

fn xml(file: &File) -> String {
    String::from_utf8(parts(file, MAIN).pop().unwrap()).unwrap()
}

fn both(file: &File, check: impl Fn(&str)) {
    check(&xml(&replay(file)));
    let json = serde_json::to_vec(&file.dump().unwrap()).unwrap();
    let items = litchi_ops::batch::from_bytes(&json, &Default::default()).unwrap();
    let change = blank().batch(items, BatchMode::BestEffort).unwrap();
    assert!(
        change
            .value()
            .iter()
            .all(|r| !matches!(r, ItemResult::Failed(_)))
    );
    check(&xml(change.file()));
}

#[test]
fn smart_tags_stay_between_their_neighbours() {
    let tag = r#"<w:p><w:smartTag w:uri="urn:schemas-microsoft-com:office:smarttags" w:element="City"><w:r><w:t>Oslo</w:t></w:r></w:smartTag></w:p>"#;
    let source = body(&format!(
        "{}{tag}{}",
        paragraph("before"),
        paragraph("after")
    ));
    both(&source, |s| {
        let (left, right) = s.split_once("<w:smartTag ").unwrap();
        assert!(left.contains("before"));
        assert!(right.contains(r#"w:element="City""#));
        assert!(
            right
                .split_once("</w:smartTag>")
                .unwrap()
                .1
                .contains("after")
        );
        assert_eq!(s.matches("Oslo").count(), 1);
    });
}

#[test]
fn nested_tables_keep_their_cell_text() {
    for (name, text) in [
        ("microsoft-office/word/word-tables-layout.docx", "N1"),
        (
            "libreoffice-core/sw/qa/extras/ooxmlexport/data/NumberedList.docx",
            "Instructions",
        ),
    ] {
        both(&sample(name), |s| {
            assert_eq!(s.matches("</w:tbl>").count(), 2, "{name}");
            let inner = s.split_once("</w:tbl>").unwrap().0;
            assert!(inner.contains(text), "{name}");
        });
    }
}

#[test]
fn revisions_keep_their_authors_dates_and_original_content() {
    let source = sample("officecli/examples/word/revisions.docx");
    let original = xml(&source);
    both(&source, |s| {
        for tag in [
            "ins",
            "del",
            "delText",
            "rPrChange",
            "pPrChange",
            "tblPrChange",
            "trPrChange",
            "tcPrChange",
            "cellIns",
            "cellDel",
            "sectPrChange",
        ] {
            let start = format!("<w:{tag}");
            let n = original.matches(&start).count();
            assert!(n > 0);
            assert_eq!(s.matches(&start).count(), n, "{tag}");
        }
        for attr in ["w:author=", "w:date="] {
            let values = |xml: &str| {
                xml.split(attr)
                    .skip(1)
                    .map(|v| v.split('"').nth(1).unwrap().to_owned())
                    .collect::<Vec<_>>()
            };
            assert_eq!(values(s), values(&original));
        }
    });
}

#[test]
fn move_ranges_close_between_paragraphs() {
    let source = sample("microsoft-office/word/word-tracked-moves.docx");
    both(&source, |s| {
        for kind in ["moveFrom", "moveTo"] {
            let start = format!("<w:{kind}RangeStart ");
            let end = format!("</w:{kind}></w:p><w:{kind}RangeEnd ");
            let (_, rest) = s.split_once(&start).unwrap();
            let (moved, _) = rest.split_once(&end).unwrap();
            assert!(moved.contains("Move this complete native paragraph"));
        }
        assert_eq!(s.matches("Move this complete native paragraph").count(), 2);
    });
}

#[test]
fn standalone_move_boundaries_need_unique_matching_ids() {
    use super::{NS, admission::refuses};
    use serde_json::json;
    let start = format!(r#"<w:moveFromRangeStart {NS} w:id="1" w:name="m" w:author="Alex"/>"#);
    let end = format!(r#"<w:moveFromRangeEnd {NS} w:id="1"/>"#);
    for boundary in [&start, &end] {
        refuses(json!({"block/1": boundary}), "block/1", "reference");
        // Old dumps could carry just the paragraph at one end.
        let wrapped = format!("<w:p {NS}>{boundary}</w:p>");
        let legacy = super::import(json!({"block/1":wrapped}));
        blank().batch(legacy, BatchMode::Atomic).unwrap();
        let source = body(&wrapped);
        let dump = source.dump().unwrap();
        assert!(!dump.items().iter().any(|i| i.command == "import"));
        assert!(
            dump.warnings()
                .iter()
                .any(|w| w.message().contains("tracked changes"))
        );
    }
    refuses(json!({"block/1":start, "block/2":start}), "block/2", "XML");
    let other = end.replace("moveFrom", "moveTo");
    let invalid = super::import(json!({"block/1":start,"block/2":other}));
    assert!(blank().batch(invalid, BatchMode::Atomic).is_err());
}

#[test]
fn a_refused_block_never_turns_removed_text_into_a_run() {
    let mark = r#"<w:p><w:bookmarkStart w:id="7" w:name="keep"/><w:bookmarkEnd w:id="7"/></w:p>"#;
    for kind in ["del", "moveFrom"] {
        let removed = format!(
            r#"<w:{kind} w:id="1" w:author="Alex"><w:r><w:t>removed</w:t></w:r></w:{kind}>"#
        );
        let file = body(&format!(
            r#"{mark}<w:p>{removed}<w:r><w:t>kept</w:t></w:r><w:r><w:entryMacro w:val="bad"/></w:r></w:p>"#
        ));
        let dump = file.dump().unwrap();
        assert_eq!(
            dump.warnings()
                .iter()
                .filter(|w| w.message().contains("tracked changes"))
                .count(),
            1
        );
        both(&file, |s| {
            assert!(s.contains("bookmarkStart"));
            assert!(s.contains("kept"));
            assert!(!s.contains("removed"));
            assert!(!s.contains("entryMacro"));
        });
    }
}

#[test]
fn a_missing_part_does_not_hide_a_separate_field_and_bookmark() {
    let source = body(
        r#"<w:p><w:r><w:commentReference w:id="3"/></w:r></w:p>
        <w:p><w:bookmarkStart w:id="1" w:name="Here"/><w:fldSimple w:instr="PAGE"><w:r><w:t>1</w:t></w:r></w:fldSimple><w:bookmarkEnd w:id="1"/></w:p>"#,
    );
    let dump = source.dump().unwrap();
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.message().contains("comments"))
    );
    assert!(
        !dump
            .warnings()
            .iter()
            .any(|w| w.message().contains("bookmarks") || w.message().contains("fields"))
    );
    both(&source, |s| {
        assert!(s.contains("bookmarkStart"));
        assert!(s.contains("fldSimple"));
        assert!(!s.contains("commentReference"));
    });
}

#[test]
fn a_failed_extra_block_keeps_both_ends_of_a_bookmarked_move() {
    let file = modify(
        &sample("microsoft-office/word/word-tracked-moves.docx"),
        MAIN,
        |s| {
            s.replace("<w:moveFromRangeStart ",r#"<w:bookmarkStart w:id="20" w:name="Here"/><w:bookmarkEnd w:id="20"/><w:moveFromRangeStart "#)
            .replace("<w:body>",r#"<w:body><w:p><w:smartTag><w:r><w:entryMacro w:val="bad"/></w:r></w:smartTag></w:p>"#)
        },
    );
    both(&file, |s| {
        assert!(s.contains("bookmarkStart"));
        assert!(s.contains("moveFromRangeStart"));
        assert!(s.contains("moveFromRangeEnd"));
        assert!(s.contains("moveToRangeEnd"));
        assert!(!s.contains("entryMacro"));
    });
}

#[test]
fn faulty_move_boundaries_do_not_displace_other_blocks() {
    let bookmark = r#"<w:bookmarkStart w:id="8" w:name="Here"/><w:r><w:t>marked</w:t></w:r><w:bookmarkEnd w:id="8"/>"#;
    let control =
        "<w:sdt><w:sdtContent><w:p><w:r><w:t>inside</w:t></w:r></w:p></w:sdtContent></w:sdt>";
    let start = r#"<w:moveFromRangeStart w:id="5" w:author="A" w:name="a"/>"#;
    let end = r#"<w:moveFromRangeEnd w:id="5"/>"#;
    let good = r#"<w:moveToRangeStart w:id="6" w:author="B" w:name="b"/><w:p><w:ins w:id="2" w:author="B"><w:r><w:t>inserted</w:t></w:r></w:ins></w:p><w:moveToRangeEnd w:id="6"/>"#;
    for broken in [
        format!("<w:p>{bookmark}{start}</w:p>"),
        format!("<w:p>{bookmark}</w:p>{end}"),
        format!("<w:p>{bookmark}</w:p>{start}{start}{end}"),
        format!("<w:p>{bookmark}</w:p><w:moveFromRangeStart/>"),
        format!("<w:p>{bookmark}</w:p><w:moveFromRangeEnd w:id=\"bad\"/>"),
        format!("<w:p>{bookmark}</w:p><w:moveFromRangeEnd w:id=\"5\"><w:r/></w:moveFromRangeEnd>"),
    ] {
        let file = body(&format!("{broken}{good}{control}"));
        let dump = file.dump().unwrap();
        assert!(
            dump.warnings()
                .iter()
                .any(|w| w.message().contains("tracked changes")),
            "{broken}"
        );
        both(&file, |s| {
            for kept in [
                "bookmarkStart",
                "marked",
                "inside",
                "inserted",
                "moveToRangeStart",
                "moveToRangeEnd",
                "<w:ins ",
            ] {
                assert!(s.contains(kept), "{broken} lost {kept}");
            }
            assert!(!s.contains("moveFromRange"), "{broken}");
        });
    }
}

#[test]
fn standalone_move_cannot_use_a_repeated_nested_partner() {
    use super::{NS, admission::refuses};
    use serde_json::json;
    let start = r#"<w:moveToRangeStart w:id="9" w:name="m" w:author="Alex"/>"#;
    let end = format!(r#"<w:moveToRangeEnd {NS} w:id="9"/>"#);
    let nested = format!("<w:p {NS}>{start}{start}</w:p>");
    refuses(
        json!({"block/1":nested,"block/2":end}),
        "block/2",
        "reference",
    );
    refuses(
        json!({"block/2":end,"block/1":nested}),
        "block/2",
        "reference",
    );
}

#[test]
fn a_rejected_extra_does_not_hide_other_optional_blocks() {
    let file = body(
        r#"<w:p><w:bookmarkStart w:id="7" w:name="Here"/><w:bookmarkEnd w:id="7"/></w:p>
        <w:p><w:smartTag w:uri="u" w:element="city"><w:r><w:t>Oslo</w:t></w:r></w:smartTag></w:p>
        <w:p><w:ins w:id="9" w:author="A"><w:r><w:entryMacro w:val="bad"/></w:r></w:ins></w:p>
        <w:p><w:del w:id="10" w:author="B"><w:r><w:delText>deleted</w:delText></w:r></w:del></w:p>"#,
    );
    let dump = file.dump().unwrap();
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.message().contains("tracked changes"))
    );
    both(&file, |s| {
        assert!(s.contains("bookmarkStart"));
        assert!(s.contains("<w:smartTag "));
        assert!(s.contains("<w:delText>deleted</w:delText>"));
        assert!(!s.contains("entryMacro"));
    });
}

#[test]
fn many_tables_preserve_spans_and_the_order_of_plain_neighbours() {
    let start =
        r#"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4680"/><w:gridCol w:w="4680"/></w:tblGrid>"#;
    let span = r#"<w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t>wide</w:t></w:r></w:p></w:tc>"#;
    let cell = "<w:tc><w:p><w:r><w:t>plain</w:t></w:r></w:p></w:tc>";
    let row = format!("<w:tr>{cell}{cell}</w:tr>");
    let report = |rows| {
        let pair = format!(
            "{start}<w:tr>{span}</w:tr></w:tbl>{}{start}{}</w:tbl>",
            paragraph("between"),
            row.repeat(rows)
        );
        body(&pair.repeat(125))
    };
    // Keep ordinary commands where they already fit.
    let small = report(1).dump().unwrap();
    assert_eq!(
        small
            .items()
            .iter()
            .filter(|i| i.kind.as_deref() == Some("table"))
            .count(),
        125
    );
    // The plain tables alone would need ten thousand run commands.
    let large = report(40);
    both(&large, |s| {
        assert_eq!(s.matches("</w:tbl>").count(), 250);
        assert_eq!(s.matches(r#"<w:gridSpan w:val="2""#).count(), 125);
        assert_eq!(s.matches(r#"<w:gridCol w:w="4680""#).count(), 500);
        assert_eq!(s.matches(">plain<").count(), 10_000);
        let mut blocks = s.split("</w:tbl>");
        for _ in 0..125 {
            assert!(blocks.next().unwrap().contains(">wide<"));
            let next = blocks.next().unwrap();
            let (before, table) = next.split_once("<w:tbl").unwrap();
            assert!(before.contains(">between<"));
            assert_eq!(table.matches(">plain<").count(), 80);
        }
    });

    // A companion table beyond the story limit must not displace just
    // the last few spans or leave the import addressing the wrong blocks.
    let too_large = modify(&large, MAIN, |s| {
        s.replacen(">plain<", &format!(">{}<", "x".repeat(3_900_000)), 1)
    });
    let dump = too_large.dump().unwrap();
    assert!(!dump.items().iter().any(|i| i.command == "import"));
    assert!(dump.warnings().iter().any(|w| {
        w.message()
            .contains("125 DOCX tables with nested tables or column spans")
    }));
}

#[test]
fn plain_short_rows_can_overflow_history_without_any_spans() {
    let cell = "<w:tc><w:p><w:r><w:t>plain</w:t></w:r></w:p></w:tc>";
    let rows = format!("<w:tr>{cell}{cell}</w:tr><w:tr>{cell}</w:tr>");
    let table = format!(
        r#"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4680"/><w:gridCol w:w="4680"/></w:tblGrid>{}</w:tbl><w:p/>"#,
        rows.repeat(8)
    );
    let source = body(&table.repeat(100));
    let dump = source.dump().unwrap();
    assert!(dump.items().iter().any(|i| i.command == "import"));
    both(&source, |s| {
        assert_eq!(s.matches("</w:tbl>").count(), 100);
        assert_eq!(s.matches("</w:tc>").count(), 2400);
        assert_eq!(s.matches(">plain<").count(), 2400);
    });
}

#[test]
fn numbered_paragraphs_travel_with_tables_when_both_exhaust_history() {
    let paragraph = format!(
        r#"<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>{}</w:t></w:r></w:p>"#,
        "word ".repeat(240)
    );
    let table = "<w:tbl><w:tblPr/><w:tblGrid/><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>";
    let source = body(&format!("{table}{}", paragraph.repeat(5)).repeat(170));
    let dump = source.dump().unwrap();
    assert!(dump.items().len() < 100);
    both(&source, |s| {
        assert_eq!(s.matches("</w:tbl>").count(), 170);
        assert_eq!(s.matches("<w:numPr>").count(), 850);
        assert_eq!(s.matches("word ").count(), 850 * 240);
    });
}
