//! Selection, snapshot metadata and review on both document owners.

use super::{REV, doc_xml, open, put, reopened, values};
use crate::{Code, Props};

const DATE: &str = "2026-03-02T05:06:00Z";

fn marker(name: &str, id: u32, before: &str) -> String {
    format!(r#"<w:{name} w:id="{id}" w:author="Ada" w:date="{DATE}">{before}</w:{name}>"#)
}

#[test]
fn marker_paths_count_siblings_and_target_only_the_selected_change() {
    let body = format!("<w:p/><w:p>{REV}{REV}</w:p><w:sectPr/>");
    for eager in [false, true] {
        let file = open(&body, eager);
        let path = "/body/p[2]/ins[2]";
        assert_eq!(values(&file, "/revision[3]")["nativePath"], path);
        assert_eq!(
            file.query("revision[@type=del][@author=Bob]")
                .unwrap()
                .count(),
            2
        );
        let one = reopened(&put(&file, path, "revision.action", "reject"));
        assert_eq!(one.query("revision").unwrap().count(), 3);
        assert_eq!(one.text().unwrap().trim(), "new");
        assert_eq!(
            values(&one, "/revision[1]")["nativePath"],
            "/body/p[2]/ins[1]"
        );
        assert_eq!(
            values(&one, "/revision[3]")["nativePath"],
            "/body/p[2]/del[2]"
        );
        for path in [
            "/revision[@author=Bob]",
            "/revision[@id=9]",
            "/revision[@type=del]",
        ] {
            let commit = file
                .edit(|tx| tx.set(path, Props::from_wire([("revision.action", "reject")])))
                .unwrap();
            let result = reopened(commit.file());
            assert_eq!(result.text().unwrap().trim(), "newoldnewold");
            assert_eq!(result.query("revision").unwrap().count(), 2);
            assert_eq!(
                commit
                    .patch()
                    .inverse()
                    .apply(commit.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                file.to_bytes().unwrap()
            );
        }
        let err = file
            .set(
                "/revision[@author=Nobody]",
                Props::from_wire([("action", "reject")]),
            )
            .unwrap_err();
        assert_eq!(err.code(), Code::PathNotFound);
    }
}

#[test]
fn structural_metadata_preserves_owner_identity_and_previous_formatting() {
    let body = format!(
        "<w:p><w:pPr><w:rPr>{}</w:rPr></w:pPr><w:r><w:t>A</w:t></w:r></w:p>
         <w:p><w:pPr><w:rPr>{}</w:rPr></w:pPr><w:r><w:t>B</w:t></w:r></w:p><w:p/>
         <w:tbl><w:tblPr>{}</w:tblPr><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid>
         <w:tr><w:trPr>{}</w:trPr><w:tc><w:tcPr>{}</w:tcPr><w:p/></w:tc></w:tr></w:tbl>
         <w:sectPr>{}</w:sectPr>",
        marker("ins", 1, ""),
        marker("del", 2, ""),
        marker(
            "tblPrChange",
            3,
            r#"<w:tblPr><w:jc w:val="right"/></w:tblPr>"#
        ),
        marker(
            "trPrChange",
            4,
            r#"<w:trPr><w:trHeight w:val="400"/></w:trPr>"#
        ),
        marker(
            "tcPrChange",
            5,
            r#"<w:tcPr><w:vAlign w:val="bottom"/></w:tcPr>"#
        ),
        marker(
            "sectPrChange",
            6,
            r#"<w:sectPr><w:pgSz w:w="10800" w:h="15840"/></w:sectPr>"#
        ),
    );
    for eager in [false, true] {
        let file = open(&body, eager);
        for (index, (name, path)) in [
            ("paraMarkIns", "/body/p[1]/pPr[1]/rPr[1]/ins[1]"),
            ("paraMarkDel", "/body/p[2]/pPr[1]/rPr[1]/del[1]"),
            ("tblPrChange", "/body/tbl[1]/tblPr[1]/tblPrChange[1]"),
            ("trPrChange", "/body/tbl[1]/tr[1]/trPr[1]/trPrChange[1]"),
            (
                "tcPrChange",
                "/body/tbl[1]/tr[1]/tc[1]/tcPr[1]/tcPrChange[1]",
            ),
            ("sectPrChange", "/body/sectPr[1]/sectPrChange[1]"),
        ]
        .into_iter()
        .enumerate()
        {
            let id = index + 1;
            let props = values(&file, &format!("/revision[{id}]"));
            assert_eq!(props["nativePath"], path);
            assert_eq!(props[&format!("{name}.author")], "Ada");
            assert_eq!(props[&format!("{name}.date")], DATE);
            assert_eq!(props[&format!("{name}.id")], id.to_string());
            assert_eq!(props.contains_key("revision.beforeLost"), id > 2);
            for action in ["accept", "reject"] {
                let output = reopened(&put(&file, path, "revision.action", action));
                assert_eq!(output.query("revision").unwrap().count(), 5);
                assert!(
                    output
                        .find(&format!("/revision[@id={id}]"))
                        .unwrap()
                        .is_none()
                );
            }
        }
        assert_eq!(
            file.query("revision[revision.beforeLost=true]")
                .unwrap()
                .count(),
            4
        );
        let group = reopened(&put(
            &file,
            "/revision[@author=Ada][@type=format]",
            "action",
            "reject",
        ));
        assert_eq!(group.query("revision").unwrap().count(), 2);
        let restored = doc_xml(&group);
        for expected in ["right", "trHeight", "bottom", "10800"] {
            assert!(restored.contains(expected), "{restored}");
        }
    }
}

#[test]
fn review_actions_are_unique_and_read_only_keys_keep_the_callers_spelling() {
    let file = open(&format!("<w:p>{REV}</w:p>"), false);
    let mut actions = [("action", "accept"), ("revision.action", "reject")];
    for _ in 0..2 {
        let err = file
            .set("/revision", Props::from_wire(actions))
            .unwrap_err();
        assert_eq!(err.code(), Code::InvalidValue);
        actions.reverse();
    }
    for key in ["NATIVEpath", "revision.beforeLost", "revision.author"] {
        let err = file
            .set(
                "/revision",
                Props::from_wire([(key, "x"), ("action", "accept")]),
            )
            .unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedProperty);
        assert_eq!(err.property_wire(), Some(key));
    }
}

#[test]
fn native_paths_in_reads_and_transactions_use_the_current_document() {
    for eager in [true, false] {
        let file = open(&format!("<w:p>{REV}</w:p>"), eager);
        let path = "/body/p[1]/ins[1]";
        assert_eq!(values(&file, path), values(&file, "/revision[1]"));
        let reviewed = file
            .edit(|tx| tx.set(path, Props::from_wire([("revision.action", "accept")])))
            .unwrap();
        assert!(reviewed.file().find(path).unwrap().is_none());
        assert_eq!(reviewed.file().query("revision").unwrap().count(), 1);
        assert_eq!(
            reviewed
                .patch()
                .inverse()
                .apply(reviewed.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            file.to_bytes().unwrap()
        );
    }
}

#[test]
fn repeated_ids_never_group_independent_insertions_or_deletions() {
    let body = format!(
        r#"<w:p><w:ins w:id="0" w:author="Ada" w:date="{DATE}"><w:r><w:t>A</w:t></w:r></w:ins>
        <w:ins w:id="0" w:author="Ada" w:date="2026-03-03T00:00:00Z"><w:r><w:t>B</w:t></w:r></w:ins>
        <w:del w:id="0" w:author="Ada" w:date="2026-03-04T00:00:00Z"><w:r><w:delText>C</w:delText></w:r></w:del>
        <w:del w:id="0" w:author="Bob"><w:r><w:delText>D</w:delText></w:r></w:del></w:p>"#
    );
    for eager in [false, true] {
        let file = open(&body, eager);
        for (path, count, accepted, rejected) in [
            ("/revision[@author=Ada]", 1, "AB", "C"),
            ("/revision[@type=ins]", 2, "AB", ""),
            ("/revision[@type=del]", 2, "AB", "ABCD"),
            ("/revision[@id=0]", 0, "AB", "CD"),
            ("/revision", 0, "AB", "CD"),
        ] {
            for (action, text) in [("accept", accepted), ("reject", rejected)] {
                let after = reopened(&put(&file, path, "action", action));
                assert_eq!(after.query("revision").unwrap().count(), count, "{path}");
                assert_eq!(after.text().unwrap(), text, "{path}");
            }
        }
    }
}

#[test]
fn contradictory_move_metadata_names_both_sides() {
    let body = format!(
        r#"<w:p><w:moveFromRangeStart w:id="1" w:author="A" w:date="{DATE}" w:name="pair"/>
        <w:moveFrom w:id="0" w:author="A"><w:r><w:delText>from</w:delText></w:r></w:moveFrom>
        <w:moveFromRangeEnd w:id="1"/><w:moveToRangeStart w:id="2" w:author="B" w:date="{DATE}" w:name="pair"/>
        <w:moveTo w:id="0" w:author="B"><w:r><w:t>to</w:t></w:r></w:moveTo>
        <w:moveToRangeEnd w:id="2"/></w:p>"#
    );
    let file = open(&body, false);
    for path in ["/revision", "/revision[@author=A]", "/revision[@id=0]"] {
        let err = file
            .set(path, Props::from_wire([("action", "accept")]))
            .unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedCapability);
        assert!(
            err.message().contains("moveFrom") && err.message().contains("moveTo"),
            "{err}"
        );
    }
}

#[test]
fn author_filter_and_review_select_the_same_names() {
    let file = open(
        &format!("<w:p>{REV}{}</w:p>", REV.replace("Ada", "ada")),
        false,
    );
    let selector = "revision[@author=ADA][@type=ins]";
    assert_eq!(file.query(selector).unwrap().count(), 2);
    let after = put(&file, &format!("/{selector}"), "action", "reject");
    assert_eq!(after.query("revision").unwrap().count(), 2);
    assert!(after.text().unwrap().is_empty());
}

#[test]
fn matching_review_actions_can_be_repeated() {
    let file = open(&format!("<w:p>{REV}</w:p>"), false);
    for first in ["action", "revision.action"] {
        for second in ["action", "revision.action"] {
            for (action, expected) in [("accept", "new"), ("reject", "old")] {
                let props = Props::from_wire([(first, action), (second, action)]);
                let result = file.set("/revision", props).unwrap();
                assert_eq!(result.text().unwrap(), expected);
            }
        }
    }
}

#[test]
fn joins_keep_the_last_paragraph_and_its_complete_properties() {
    let tail = r#"<w:p w:rsidR="33333333"><w:pPr><w:pStyle w:val="Tail"/><w:numPr><w:numId w:val="2"/></w:numPr><w:sectPr><w:pgSz w:w="15000"/></w:sectPr></w:pPr></w:p>"#;
    for (kind, action) in [("del", "accept"), ("ins", "reject")] {
        let first = format!(
            r#"<w:p><w:pPr><w:pStyle w:val="First"/><w:rPr>{}</w:rPr><w:sectPr/></w:pPr><w:r><w:t>A</w:t></w:r></w:p>"#,
            marker(kind, 1, "")
        );
        let middle = format!(
            r#"<w:p><w:pPr><w:rPr>{}</w:rPr></w:pPr><w:r><w:t>B</w:t></w:r></w:p>"#,
            marker(kind, 2, "")
        );
        let payload = "<w:r><w:t>A</w:t></w:r><w:r><w:t>B</w:t></w:r>";
        for eager in [false, true] {
            for (end, expected) in [
                (tail, tail.replace("</w:p>", &format!("{payload}</w:p>"))),
                ("<w:p/>", format!("<w:p>{payload}</w:p>")),
            ] {
                let input = open(&format!("{first}{middle}{end}<w:sectPr/>"), eager);
                let commit = input
                    .edit(|tx| tx.set("/revision", Props::from_wire([("action", action)])))
                    .unwrap();
                let xml = doc_xml(&reopened(commit.file()));
                assert!(
                    xml.contains(&format!("<w:body>{expected}<w:sectPr/>")),
                    "{xml}"
                );
                assert_eq!(
                    commit
                        .patch()
                        .inverse()
                        .apply(commit.file())
                        .unwrap()
                        .to_bytes()
                        .unwrap(),
                    input.to_bytes().unwrap()
                );
            }
        }
    }
}

#[test]
fn removing_the_mark_before_a_table_prepends_only_to_the_first_cell() {
    let body = r#"<w:p><w:pPr><w:rPr><w:del w:id="1" w:author="Ada"/></w:rPr></w:pPr><w:r><w:t>A</w:t></w:r></w:p><w:tbl><w:tblPr/><w:tblGrid/><w:tr><w:tc><w:tcPr><w:tcW w:w="3040" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:t>B</w:t></w:r></w:p></w:tc><w:tc><w:p/></w:tc></w:tr></w:tbl><w:p/>"#;
    let reviewed = reopened(&put(&open(body, false), "/revision", "action", "accept"));
    let xml = doc_xml(&reviewed);
    assert!(xml.contains("<w:body><w:tbl>"), "{xml}");
    assert!(xml.contains(r#"<w:tcW w:w="3040" w:type="dxa"/>"#));
    assert!(xml.contains(r#"<w:jc w:val="right"/></w:pPr><w:r><w:t>A</w:t></w:r><w:r><w:t>B</w:t></w:r></w:p></w:tc><w:tc><w:p/></w:tc>"#), "{xml}");
}

#[test]
fn deletion_inside_an_insertion_can_be_reviewed_independently() {
    let deletion = r#"<w:del w:id="2" w:author="Ben"><w:r><w:delText xml:space="preserve">B</w:delText></w:r></w:del>"#;
    let body = format!(
        r#"<w:p><w:ins w:id="1" w:author="Ada" xmlns:x="urn:kept"><w:r><w:t>A</w:t></w:r>{deletion}<w:r><w:t>C</w:t></w:r></w:ins></w:p>"#
    );
    for eager in [false, true] {
        let file = open(&body, eager);
        let inner = "/body/p[1]/ins[1]/del[1]";
        assert_eq!(file.query("revision").unwrap().count(), 2);
        assert_eq!(values(&file, "/revision[2]")["nativePath"], inner);
        assert_eq!(values(&file, inner)["author"], "Ben");
        for path in [inner, "/revision[@author=Ben]"] {
            for (action, text) in [("accept", "AC"), ("reject", "ABC")] {
                let reviewed = reopened(&put(&file, path, "action", action));
                assert_eq!(reviewed.query("revision").unwrap().count(), 1);
                assert_eq!(values(&reviewed, "/revision[1]")["author"], "Ada");
                assert_eq!(reviewed.text().unwrap(), text);
                assert!(!doc_xml(&reviewed).contains("delText"));
            }
        }
        let outer = reopened(&put(&file, "/revision[1]", "action", "accept"));
        assert_eq!(outer.query("revision").unwrap().count(), 1);
        assert_eq!(values(&outer, "/revision[1]")["author"], "Ben");
        assert!(doc_xml(&outer).contains(r#"<w:delText xml:space="preserve">B</w:delText>"#));
        for (action, text) in [("accept", "AC"), ("reject", "")] {
            let reviewed = reopened(&put(&file, "/revision", "action", action));
            assert_eq!(reviewed.query("revision").unwrap().count(), 0);
            assert_eq!(reviewed.text().unwrap(), text);
        }
    }
}

#[test]
fn review_batches_use_positions_after_the_previous_edit_and_undo_exactly() {
    use crate::{BatchMode, batch};
    let input = open(
        r#"<w:p><w:pPr><w:rPr><w:del w:id="1" w:author="Ada"/></w:rPr></w:pPr><w:ins w:id="2" w:author="Ada"><w:del w:id="3" w:author="Ben"><w:r><w:delText>A</w:delText></w:r></w:del></w:ins></w:p><w:p><w:r><w:t>B</w:t></w:r></w:p>"#,
        false,
    );
    let items = batch::from_bytes(
        br#"[
        {"command":"set","path":"/revision[1]","props":{"action":"accept"}},
        {"command":"set","path":"/revision[2]","props":{"action":"reject"}},
        {"command":"set","path":"/revision[1]","props":{"action":"accept"}}
    ]"#,
        &batch::SourceLimits::default(),
    )
    .unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = input.batch(&items, mode).unwrap();
        let reviewed = reopened(result.file());
        assert_eq!(reviewed.text().unwrap(), "AB");
        assert_eq!(reviewed.query("revision").unwrap().count(), 0);
        assert_eq!(
            result
                .patch()
                .inverse()
                .apply(result.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            input.to_bytes().unwrap()
        );
    }
}

#[test]
fn word_paragraph_moves_settle_both_marks_and_both_runs() {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/microsoft-office/word/word-tracked-moves.docx");
    let input = std::fs::read(path).unwrap();
    let file = crate::open_bytes(input.clone()).unwrap();
    assert_eq!(file.query("revision").unwrap().count(), 4);
    for (action, after) in [("accept", true), ("reject", false)] {
        for path in [
            "/revision[1]",
            "/revision[2]",
            "/revision[3]",
            "/revision[4]",
            "/revision",
        ] {
            let commit = file
                .edit(|tx| tx.set(path, Props::from_wire([("revision.action", action)])))
                .unwrap();
            let reviewed = reopened(commit.file());
            assert_eq!(reviewed.query("revision").unwrap().count(), 0, "{path}");
            let xml = doc_xml(&reviewed);
            assert!(!xml.contains("w:move"), "{path}");
            assert_eq!(xml.matches("SOURCE_018").count(), 1);
            assert_eq!(xml.matches("<w:p ").count(), 6);
            assert_eq!(
                xml.find("SOURCE_018").unwrap() > xml.find("DESTINATION_018").unwrap(),
                after
            );
            assert_eq!(
                commit
                    .patch()
                    .inverse()
                    .apply(commit.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                input
            );
        }
    }
}

#[test]
fn reviewing_one_move_does_not_claim_an_unrelated_paragraph_mark() {
    let body = format!(
        r#"<w:p><w:pPr><w:rPr><w:moveFrom w:id="7" w:author="Ben"/></w:rPr></w:pPr></w:p>
        <w:p><w:moveFromRangeStart w:id="1" w:name="pair" w:author="Ada" w:date="{DATE}"/>{}<w:moveFromRangeEnd w:id="1"/>
        <w:moveToRangeStart w:id="3" w:name="pair" w:author="Ada" w:date="{DATE}"/>{}<w:moveToRangeEnd w:id="3"/></w:p>"#,
        marker("moveFrom", 2, "<w:r><w:t>A</w:t></w:r>"),
        marker("moveTo", 4, "<w:r><w:t>B</w:t></w:r>")
    );
    let file = open(&body, false);
    let reviewed = reopened(&put(&file, "/revision[@author=Ada]", "action", "accept"));
    assert_eq!(reviewed.query("revision").unwrap().count(), 1);
    assert_eq!(values(&reviewed, "/revision[1]")["author"], "Ben");
    assert!(doc_xml(&reviewed).contains("<w:t>B</w:t>"));
}

#[test]
fn a_nested_deletion_needs_an_inline_insertion_owner() {
    let deletion = marker("del", 2, "<w:r><w:delText>D</w:delText></w:r>");
    let body = format!("<w:p><w:r>{}</w:r></w:p>", marker("ins", 1, &deletion));
    let original = open(&body, false);
    let error = original
        .set("/revision[2]", Props::from_wire([("action", "reject")]))
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedCapability);
    assert!(doc_xml(&original).contains(&deletion));
}

#[test]
fn the_first_selected_unpaired_mark_names_its_own_side() {
    let body = r#"<w:p><w:pPr><w:rPr><w:moveTo w:id="1" w:author="Ada"/></w:rPr></w:pPr></w:p>
        <w:p><w:pPr><w:rPr><w:moveFrom w:id="2" w:author="Ben"/></w:rPr></w:pPr></w:p>"#;
    let file = open(body, false);
    for (path, name) in [
        ("/revision", "Paragraph Mark Move To"),
        ("/revision[2]", "Paragraph Mark Move From"),
    ] {
        let error = file
            .set(path, Props::from_wire([("action", "reject")]))
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedCapability);
        assert!(error.message().contains(name), "{error}");
    }
}

#[test]
fn matching_empty_move_names_do_not_establish_a_pair() {
    let half = |side: &str, id: u32| {
        format!(
            r#"<w:{side}RangeStart w:id="{id}" w:author="Ada" w:date="{DATE}" w:name=""/>{}<w:{side}RangeEnd w:id="{id}"/>"#,
            marker(side, id + 1, "<w:r><w:t>X</w:t></w:r>")
        )
    };
    let file = open(
        &format!("<w:p>{}{}</w:p>", half("moveFrom", 1), half("moveTo", 3)),
        false,
    );
    for action in ["accept", "reject"] {
        let error = file
            .set("/revision", Props::from_wire([("action", action)]))
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedCapability);
        assert!(error.message().contains("w:name"), "{error}");
    }
}

#[test]
fn move_pairing_keeps_multiple_runs_with_the_right_named_range() {
    let half = |side: &str, name: &str, id: u32| {
        let runs = marker(side, id + 1, &format!("<w:r><w:t>{name}</w:t></w:r>"));
        format!(
            r#"<w:{side}RangeStart w:id="{id}" w:author="Ada" w:date="{DATE}" w:name="{name}"/>{runs}{runs}<w:{side}RangeEnd w:id="{id}"/>"#
        )
    };
    let body = format!(
        "<w:p>{}{}{}{}</w:p>",
        half("moveTo", "A", 1),
        half("moveFrom", "B", 4),
        half("moveFrom", "A", 7),
        half("moveTo", "B", 10)
    );
    let file = open(&body, false);
    for action in ["accept", "reject"] {
        let reviewed = put(&file, "/revision[6]", "action", action);
        assert_eq!(reviewed.query("revision").unwrap().count(), 4);
        let xml = doc_xml(&reviewed);
        assert!(!xml.contains(r#"w:name="A""#));
        assert_eq!(xml.matches(r#"w:name="B""#).count(), 2);
        assert_eq!(xml.matches("<w:t>A</w:t>").count(), 2);
    }
}

#[test]
fn intervening_ranges_stay_between_joined_runs() {
    let left = "<w:r><w:t>A</w:t></w:r>";
    let right = "<w:r><w:t>B</w:t></w:r>";
    for (kind, action) in [("del", "accept"), ("ins", "reject")] {
        for gap in [
            r#"<w:bookmarkEnd w:id="1"/><w:bookmarkStart w:id="2" w:name="b"/>"#,
            r#"<w:commentRangeEnd w:id="3"/><w:proofErr w:type="spellStart"/>"#,
            r#"<w:permStart w:id="4" w:edGrp="everyone"/><w:permEnd w:id="4"/>"#,
            r#"<w:moveFromRangeEnd w:id="5"/><w:moveToRangeEnd w:id="6"/>"#,
            r#"<w:customXmlDelRangeEnd w:id="7"/><w:customXmlInsRangeEnd w:id="8"/>"#,
        ] {
            let input = open(
                &format!(
                    r#"<w:p><w:pPr><w:rPr>{}</w:rPr></w:pPr>{left}</w:p>{gap}<w:p><w:pPr><w:jc w:val="right"/></w:pPr>{right}</w:p>"#,
                    marker(kind, 9, "")
                ),
                false,
            );
            let reviewed = put(&input, "/revision[1]", "action", action);
            let xml = doc_xml(&reviewed);
            assert!(
                xml.contains(&format!("</w:pPr>{left}{gap}{right}</w:p>")),
                "{xml}"
            );
            assert_eq!(values(&reviewed, "/body/p[1]")["align"], "right");
        }
    }
}

#[test]
fn block_controls_become_inline_only_around_their_own_text() {
    let a = r#"<w:p><w:pPr><w:rPr><w:del w:id="1" w:author="A"/></w:rPr></w:pPr><w:r><w:t>A</w:t></w:r></w:p>"#;
    let b = r#"<w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:t>B</w:t></w:r></w:p>"#;
    let wrap = |x: &str| {
        format!(
            r#"<w:sdt><w:sdtPr><w:id w:val="77"/></w:sdtPr><w:sdtContent>{x}</w:sdtContent></w:sdt>"#
        )
    };
    for (body, expected) in [
        (
            format!("{}{b}", wrap(a)),
            format!("{}<w:r><w:t>B</w:t></w:r>", wrap("<w:r><w:t>A</w:t></w:r>")),
        ),
        (
            format!("{a}{}", wrap(b)),
            format!("<w:r><w:t>A</w:t></w:r>{}", wrap("<w:r><w:t>B</w:t></w:r>")),
        ),
        (
            wrap(&format!("{a}{b}")),
            "<w:r><w:t>A</w:t></w:r><w:r><w:t>B</w:t></w:r>".to_owned(),
        ),
    ] {
        let xml = doc_xml(&put(&open(&body, false), "/revision", "action", "accept"));
        assert!(
            xml.contains(&format!(r#"<w:jc w:val="right"/></w:pPr>{expected}</w:p>"#)),
            "{xml}"
        );
    }
    for (body, name) in [
        (format!("{a}{}", wrap(&format!("{b}<w:p/>"))), "w:sdt"),
        (
            format!(r#"<w:customXml w:element="item">{a}</w:customXml>{b}"#),
            "w:customXml",
        ),
        (format!("{a}<w:altChunk/>"), "Paragraph Mark"),
    ] {
        let file = open(&body, false);
        let original = file.to_bytes().unwrap();
        let error = file
            .set("/revision", Props::from_wire([("action", "accept")]))
            .unwrap_err();
        assert!(error.message().contains(name), "{error}");
        assert_eq!(file.to_bytes().unwrap(), original);
    }
}

#[test]
fn removing_a_whole_final_cell_paragraph_cannot_consume_the_next_cell() {
    let kept = "<w:p><w:r><w:t>A</w:t></w:r></w:p>";
    let other = "<w:tc><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc>";
    let deleted = marker("del", 2, "<w:r><w:delText>gone</w:delText></w:r>");
    let body = format!(
        "<w:tbl><w:tr><w:tc>{kept}<w:p><w:pPr><w:rPr>{}</w:rPr></w:pPr>{deleted}</w:p></w:tc>{other}</w:tr></w:tbl>",
        marker("del", 1, "")
    );
    let file = open(&body, true);
    let reviewed = put(&file, "/revision", "action", "accept");
    assert!(doc_xml(&reviewed).contains(&format!("{kept}</w:tc>{other}")));
    let mark_only = put(&file, "/revision[1]", "action", "accept");
    assert_eq!(mark_only.query("revision").unwrap().count(), 1);
    assert!(doc_xml(&mark_only).contains(&format!("{deleted}</w:p></w:tc>{other}")));
}

fn moved_paragraph(side: &str, start: u32, extra: &str) -> String {
    let run = marker(side, start + 2, "<w:r><w:t>S</w:t></w:r>");
    format!(
        r#"<w:p><w:pPr><w:rPr><w:{side} w:id="{start}" w:author="Ada" w:date="{DATE}"/></w:rPr></w:pPr><w:{side}RangeStart w:id="{id}" w:author="Ada" w:date="{DATE}" w:name="pair"/>{run}{extra}</w:p><w:{side}RangeEnd w:id="{id}"/>"#,
        id = start + 1
    )
}

#[test]
fn a_paragraph_move_never_puts_surplus_runs_into_its_neighbour() {
    let deleted = marker("del", 7, "<w:r><w:delText>cut</w:delText></w:r>");
    let plain = "<w:r><w:t>plain</w:t></w:r>";
    for (from, to, action, side) in [
        ("", deleted.as_str(), "reject", "Paragraph Mark Move To"),
        ("", plain, "reject", "Paragraph Mark Move To"),
        (plain, "", "accept", "Paragraph Mark Move From"),
    ] {
        let first = moved_paragraph("moveFrom", 1, from);
        let second = moved_paragraph("moveTo", 4, to);
        let body = format!(
            "{first}<w:p><w:r><w:t>mid</w:t></w:r></w:p>{second}<w:p><w:r><w:t>q</w:t></w:r></w:p>"
        );
        let file = open(&body, false);
        let bytes = file.to_bytes().unwrap();
        for path in ["/revision", "/revision[1]", "/revision[4]"] {
            let error = file
                .set(path, Props::from_wire([("action", action)]))
                .unwrap_err();
            assert_eq!(error.code(), Code::UnsupportedCapability);
            assert!(error.message().contains(side), "{error}");
            assert_eq!(file.to_bytes().unwrap(), bytes);
        }
    }
}

proptest::proptest! {
    #![proptest_config(proptest::test_runner::Config { cases: 48, failure_persistence: None, ..Default::default() })]
    #[test]
    fn bulk_review_keeps_each_unrelated_paragraph(
        accept in proptest::bool::ANY,
        reverse in proptest::bool::ANY,
        neighbours in proptest::collection::vec("[a-z]{1,8}", 3..8)
    ) {
        let mark = marker(if accept {"del"} else {"ins"}, 8, "");
        let start = r#"<w:bookmarkStart w:id="10" w:name="book"/>"#;
        let end = r#"<w:bookmarkEnd w:id="10"/>"#;
        let left = format!("<w:p><w:pPr><w:rPr>{mark}</w:rPr></w:pPr>{start}<w:r><w:t>A</w:t></w:r></w:p>");
        let para = |text:&str| format!("<w:p><w:r><w:t>{text}</w:t></w:r></w:p>");
        let (mut first,mut second) = (moved_paragraph("moveFrom",1,""),moved_paragraph("moveTo",4,""));
        if reverse { std::mem::swap(&mut first,&mut second); }
        let mut body = format!("{left}{end}{}",para("B"));
        let mut expected = vec!["AB"];
        for (n, text) in neighbours.iter().enumerate() {
            if n==0 || n==2 {
                body.push_str(if n==0 {&first} else {&second});
                if (n==0)==(reverse==accept) {expected.push("S");}
                body.push_str(r#"<w:proofErr w:type="spellStart"/>"#);
            }
            body.push_str(&para(text));
            expected.push(text);
        }
        let source = open(&body,reverse);
        let file = put(&source,"/revision","action", if accept {"accept"} else {"reject"});
        let result = reopened(&file);
        proptest::prop_assert_eq!(result.query("revision").unwrap().count(),0);
        proptest::prop_assert_eq!(result.text().unwrap(),expected.join("\n"));
    }
}

#[test]
fn a_bookmark_before_the_move_range_end_keeps_its_text_position() {
    let anchors =
        r#"<w:bookmarkStart w:id="55" w:name="mark"/><w:bookmarkEnd w:id="55"></w:bookmarkEnd>"#;
    for (side, opposite, action) in [
        ("moveFrom", "moveTo", "accept"),
        ("moveTo", "moveFrom", "reject"),
    ] {
        let first = moved_paragraph(side, 1, "").replace("</w:p>", &format!("</w:p>{anchors}"));
        let last = moved_paragraph(opposite, 4, "");
        let file = open(
            &format!("{first}<w:p><w:r><w:t>mid</w:t></w:r></w:p>{last}<w:p/>"),
            false,
        );
        let reviewed = put(&file, "/revision[3]", "action", action);
        let xml = doc_xml(&reviewed);
        assert!(
            xml.contains(&format!("<w:p>{anchors}<w:r><w:t>mid</w:t></w:r></w:p>")),
            "{xml}"
        );
        assert_eq!(reviewed.query("revision").unwrap().count(), 0);
    }
}

#[test]
fn a_move_ending_a_cell_must_not_restructure_the_adjacent_cell() {
    let first = moved_paragraph("moveFrom", 1, "");
    let last = moved_paragraph("moveTo", 4, "");
    let body = format!(
        "<w:tbl><w:tr><w:tc><w:p><w:r><w:t>before</w:t></w:r></w:p>{first}</w:tc><w:tc><w:p><w:r><w:t>other</w:t></w:r></w:p></w:tc></w:tr></w:tbl>{last}<w:p/>"
    );
    let file = open(&body, false);
    let original = file.to_bytes().unwrap();
    let error = file
        .set("/revision", Props::from_wire([("action", "accept")]))
        .unwrap_err();
    assert!(
        error.message().contains("Paragraph Mark Move From"),
        "{error}"
    );
    assert_eq!(file.to_bytes().unwrap(), original);
}

fn marked_paragraph(kind: &str, contents: &str) -> String {
    let mark = marker(kind, 1, "");
    format!("<w:p><w:pPr><w:rPr>{mark}</w:rPr></w:pPr>{contents}</w:p>")
}

#[test]
fn terminal_marks_keep_the_last_paragraph_and_do_not_block_bulk_review() {
    let kept = "<w:r><w:t>last</w:t></w:r>";
    for (kind, action) in [("ins", "reject"), ("del", "accept")] {
        let last = marked_paragraph(kind, kept);
        let prefix = marked_paragraph(kind, "<w:r><w:t>A</w:t></w:r>");
        for body in [
            format!("{last}<w:sectPr/>"),
            format!("<w:tbl><w:tr><w:tc>{last}</w:tc><w:tc><w:p/></w:tc></w:tr></w:tbl>"),
            format!("<w:p><w:r><w:pict><w:txbxContent>{last}</w:txbxContent></w:pict></w:r></w:p>"),
        ] {
            let file = open(
                &format!("{prefix}<w:p><w:r><w:t>B</w:t></w:r></w:p>{body}"),
                false,
            );
            let reviewed = reopened(&put(&file, "/revision", "action", action));
            let xml = doc_xml(&reviewed);
            assert!(xml.contains("<w:t>A</w:t></w:r><w:r><w:t>B</w:t>"), "{xml}");
            assert!(xml.contains(&format!("{kept}</w:p>")), "{xml}");
            assert_eq!(reviewed.query("revision").unwrap().count(), 0);
        }
    }
}

#[test]
fn whole_chains_end_with_one_required_empty_paragraph() {
    for (kind, action, tag) in [("ins", "reject", "t"), ("del", "accept", "delText")] {
        let run = marker(kind, 2, &format!("<w:r><w:{tag}>remove</w:{tag}></w:r>"));
        for count in [1, 2, 3] {
            let paragraphs = marked_paragraph(kind, &run).repeat(count);
            for (start, end) in [
                ("", "<w:sectPr/>"),
                ("<w:tbl><w:tr><w:tc>", "</w:tc></w:tr></w:tbl>"),
            ] {
                let input = open(&format!("{start}{paragraphs}{end}"), true);
                let output = put(&input, "/revision", "action", action);
                let xml = doc_xml(&output);
                assert_eq!(xml.matches("<w:p>").count(), 1, "{xml}");
                assert!(!xml.contains("remove"), "{xml}");
                assert_eq!(output.query("revision").unwrap().count(), 0);
            }
        }
    }
}

#[test]
fn rejecting_the_last_inserted_paragraph_keeps_an_empty_cell_paragraph() {
    let kept = "<w:p><w:r><w:t>A</w:t></w:r></w:p>";
    let added = marked_paragraph("ins", &marker("ins", 2, "<w:r><w:t>new</w:t></w:r>"));
    let file = open(
        &format!("<w:tbl><w:tr><w:tc>{kept}{added}</w:tc></w:tr></w:tbl>"),
        false,
    );
    let xml = doc_xml(&put(&file, "/revision", "action", "reject"));
    assert!(xml.contains(&format!("{kept}<w:p>")), "{xml}");
    assert!(!xml.contains(">new<"), "{xml}");
}

#[test]
fn disappearing_paragraphs_leave_the_following_block_intact() {
    let toc = r#"<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val="Table of Contents"/></w:docPartObj></w:sdtPr><w:sdtContent><w:p><w:r><w:t>Contents</w:t></w:r></w:p><w:p><w:r><w:t>Entry</w:t></w:r></w:p></w:sdtContent></w:sdt>"#;
    let custom =
        r#"<w:customXml w:element="item"><w:p><w:r><w:t>data</w:t></w:r></w:p></w:customXml>"#;
    for (kind, action, tag) in [("ins", "reject", "t"), ("del", "accept", "delText")] {
        let gone = marked_paragraph(
            kind,
            &marker(kind, 2, &format!("<w:r><w:{tag}>gone</w:{tag}></w:r>")),
        );
        for block in [toc, custom] {
            for count in [1, 2] {
                let body = format!("<w:p/>{}{block}<w:p/>", gone.repeat(count));
                let file = open(&body, false);
                let result = put(&file, "/revision", "action", action);
                assert!(doc_xml(&result).contains(&format!("<w:p/>{block}<w:p/>")));
                assert_eq!(result.query("revision").unwrap().count(), 0);
            }
        }
    }
}

#[test]
fn a_control_joins_the_first_table_paragraph_when_its_scope_is_unchanged() {
    let paragraph = marked_paragraph("del", "<w:r><w:t>A</w:t></w:r>");
    let table = "<w:tbl><w:tr><w:tc><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc></w:tr></w:tbl>";
    let source = open(
        &format!("<w:sdt><w:sdtContent>{paragraph}</w:sdtContent></w:sdt>{table}"),
        false,
    );
    let xml = doc_xml(&put(&source, "/revision", "action", "accept"));
    assert!(xml.contains("<w:tc><w:p><w:sdt><w:sdtContent><w:r><w:t>A</w:t></w:r></w:sdtContent></w:sdt><w:r><w:t>B</w:t></w:r></w:p>"),"{xml}");
}

#[test]
fn bookmarks_around_a_control_paragraph_remain_around_its_runs() {
    let start = r#"<w:bookmarkStart w:id="5" w:name="q"/>"#;
    let end = r#"<w:bookmarkEnd w:id="5"/>"#;
    let run = "<w:r><w:t>A</w:t></w:r>";
    let a = marked_paragraph("del", run);
    let file = open(
        &format!(
            "<w:sdt><w:sdtContent>{start}{a}{end}</w:sdtContent></w:sdt><w:p><w:r><w:t>B</w:t></w:r></w:p>"
        ),
        false,
    );
    let result = put(&file, "/revision", "action", "accept");
    let xml = doc_xml(&result);
    assert!(xml.contains(&format!("<w:p><w:sdt><w:sdtContent>{start}{run}{end}</w:sdtContent></w:sdt><w:r><w:t>B</w:t></w:r></w:p>")),"{xml}");
}

#[test]
fn text_before_a_move_range_joins_the_next_paragraph_in_either_order() {
    for (side, other, kind, action) in [
        ("moveFrom", "moveTo", "del", "accept"),
        ("moveTo", "moveFrom", "ins", "reject"),
    ] {
        let first = moved_paragraph(side, 10, "");
        let last = moved_paragraph(other, 20, "");
        let prefix = "<w:r><w:t>keep </w:t></w:r>";
        let mark = marked_paragraph(kind, prefix).replace("Ada", "Ben");
        let rest =
            format!("<w:p><w:r><w:t>mid</w:t></w:r></w:p>{last}<w:p><w:r><w:t>q</w:t></w:r></w:p>");
        let direct = first.replace("</w:pPr>", &format!("</w:pPr>{prefix}"));
        let file = open(&format!("{mark}{first}{rest}"), false);
        let expected = "keep mid\nS\nq";
        for input in [open(&format!("{direct}{rest}"), true), file.clone()] {
            assert_eq!(
                put(&input, "/revision", "action", action).text().unwrap(),
                expected
            );
        }
        for order in [["Ben", "Ada"], ["Ada", "Ben"]] {
            let mut current = file.clone();
            for author in order {
                current = put(
                    &current,
                    &format!("/revision[@author={author}]"),
                    "action",
                    action,
                );
            }
            assert_eq!(reopened(&current).text().unwrap(), expected);
            assert_eq!(current.query("revision").unwrap().count(), 0);
        }
    }
}

#[test]
fn reviewing_only_the_mark_above_a_toc_preserves_independent_text_revisions() {
    let toc = "<w:sdt><w:sdtContent><w:p><w:r><w:t>Contents</w:t></w:r></w:p><w:p/></w:sdtContent></w:sdt>";
    for (kind, action, tag) in [("ins", "reject", "t"), ("del", "accept", "delText")] {
        let run = marker(kind, 2, &format!("<w:r><w:{tag}>undecided</w:{tag}></w:r>"));
        let body = format!("{}{toc}", marked_paragraph(kind, &run));
        let input = open(&body, false);
        let output = put(&input, "/revision[1]", "action", action);
        assert_eq!(output.query("revision").unwrap().count(), 1);
        assert!(doc_xml(&output).contains(&format!("{run}</w:p>{toc}")));
    }
}

#[test]
fn terminal_marks_inside_block_controls_do_not_join_outside_the_story() {
    for (kind, action) in [("ins", "reject"), ("del", "accept")] {
        let p = marked_paragraph(kind, "<w:r><w:t>last</w:t></w:r>");
        let inner = format!("<w:sdt><w:sdtContent><w:p/>{p}</w:sdtContent></w:sdt>");
        let body = format!("<w:tbl><w:tr><w:tc>{inner}</w:tc><w:tc><w:p/></w:tc></w:tr></w:tbl>");
        let file = open(&body, false);
        let reviewed = put(&file, "/revision", "action", action);
        assert_eq!(reviewed.query("revision").unwrap().count(), 0);
        assert!(
            doc_xml(&reviewed)
                .contains("<w:t>last</w:t></w:r></w:p></w:sdtContent></w:sdt></w:tc>")
        );
    }
}

#[test]
fn the_prefix_of_a_final_moved_paragraph_stays_in_the_document() {
    let first = moved_paragraph("moveTo", 20, "");
    let last = moved_paragraph("moveFrom", 10, "")
        .replace("</w:pPr>", "</w:pPr><w:r><w:t>prefix</w:t></w:r>");
    let file = open(
        &format!("{first}<w:p><w:r><w:t>mid</w:t></w:r></w:p>{last}<w:sectPr/>"),
        false,
    );
    assert_eq!(
        put(&file, "/revision", "action", "accept").text().unwrap(),
        "S\nmid\nprefix"
    );
}

#[test]
fn a_move_does_not_claim_an_unrelated_mark_in_a_discarded_row() {
    let row = marker("del", 5, "");
    let table = format!(
        r#"<w:tbl><w:tr><w:trPr>{row}</w:trPr><w:tc><w:p><w:pPr><w:rPr><w:moveFrom w:id="7" w:author="Ben"/></w:rPr></w:pPr></w:p></w:tc></w:tr><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>"#
    );
    let first = moved_paragraph("moveFrom", 10, "");
    let last = moved_paragraph("moveTo", 20, "");
    let file = open(&format!("{table}{first}<w:p/>{last}<w:p/>"), false);
    let result = put(&file, "/revision[@author=Ada]", "action", "accept");
    assert_eq!(result.query("revision").unwrap().count(), 0);
    assert_eq!(doc_xml(&result).matches("<w:t>S</w:t>").count(), 1);
}

#[test]
fn an_empty_middle_paragraph_does_not_hide_the_prefix_before_a_control() {
    let left = marked_paragraph("ins", "<w:r><w:t>A</w:t></w:r>");
    let middle = marked_paragraph("ins", "");
    let right = "<w:p><w:r><w:t>B</w:t></w:r></w:p>";
    let wrap = |p: &str| format!("<w:sdt><w:sdtContent>{p}</w:sdtContent></w:sdt>");
    let body = format!("{}{middle}{}", wrap(&left), wrap(right));
    let result = put(&open(&body, false), "/revision", "action", "reject");
    assert_eq!(result.text().unwrap(), "AB");
    assert_eq!(doc_xml(&result).matches("<w:sdt>").count(), 2);
}

#[test]
fn a_single_empty_control_does_not_take_ownership_of_the_joined_text() {
    let run = "<w:r><w:t>A</w:t></w:r>";
    let control = r#"<w:sdt><w:sdtPr><w:id w:val="77"/></w:sdtPr><w:sdtContent><w:p/></w:sdtContent></w:sdt>"#;
    for (kind, action) in [("ins", "reject"), ("del", "accept")] {
        let first = marked_paragraph(kind, run);
        let file = open(&format!("{first}{control}"), false);
        let result = put(&file, "/revision", "action", action);
        let xml = doc_xml(&result);
        assert!(
            xml.contains(&format!(
                "<w:p>{run}{}</w:p>",
                control.replace("<w:p/>", "")
            )),
            "{xml}"
        );
    }
}

#[path = "bulk_tests.rs"]
mod bulk;

#[path = "story_tests.rs"]
mod stories;
