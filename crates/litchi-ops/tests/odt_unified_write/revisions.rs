//! Writer stores deleted paragraphs in the declaration and live text between markers.
use super::{File, FileFormat, marks::set, prop, regressions::document, reopen, text};
use litchi_ops::{
    BatchMode, Code, ItemResult, Props,
    batch::{Options, Unsupported},
    create,
};

const CHANGES: &str = r#"<text:tracked-changes xmlns:dc="http://purl.org/dc/elements/1.1/">
<text:changed-region xml:id="gone"><text:deletion><office:change-info><dc:creator>Ada</dc:creator><dc:date>2026-01-02T10:15:00</dc:date><text:p>reason</text:p></office:change-info><text:p>o&amp;ld</text:p></text:deletion></text:changed-region>
<text:changed-region text:id="new"><text:insertion><office:change-info><dc:creator>Ada</dc:creator></office:change-info></text:insertion></text:changed-region>
<text:changed-region text:id="font"><text:format-change><office:change-info><dc:creator>Bob</dc:creator></office:change-info></text:format-change></text:changed-region>
</text:tracked-changes>"#;
const BODY: &str = r#"<text:p>First <text:change-start text:change-id="new"/>new<text:change-end text:change-id="new"/><text:change text:change-id="gone"/> <text:change-start text:change-id="font"/><text:span text:style-name="B">word</text:span><text:change-end text:change-id="font"/> here</text:p>"#;
const BOLD: &str = r#"<style:style style:name="B" style:family="text"><style:text-properties fo:font-weight="bold"/></style:style>"#;

fn tracked() -> File {
    document(BOLD, &format!("{CHANGES}{BODY}"))
}

fn review(file: &File, path: &str, action: &str) -> File {
    reopen(
        &file
            .set(path, Props::from_wire([("action", action)]))
            .unwrap_or_else(|error| {
                panic!(
                    "{path} {action} {error} {:?}",
                    std::error::Error::source(&error)
                )
            }),
    )
}

#[test]
fn declarations_resolve_ids_and_exclude_review_comments_from_text() {
    let doc = tracked();
    assert_eq!(doc.get("/").unwrap().view().children().count(), 6);
    assert_eq!(doc.query("revision[@author=Ada]").unwrap().count(), 2);
    assert_eq!(doc.query("revision[@type=format]").unwrap().count(), 1);
    assert_eq!(doc.query("revision[@id=new]").unwrap().count(), 1);
    assert_eq!(text(&doc, "/revision[1]"), "o&ld");
    assert_eq!(
        prop(&doc, "/revision[1]", "date").as_deref(),
        Some("2026-01-02T10:15:00")
    );
    assert_eq!(text(&doc, "/revision[@ID=new]"), "new");
    assert_eq!(text(&doc, "/revision[@AUTHOR=Bob]"), "word");
    assert_eq!(text(&doc, "/body/p[1]"), "First new word here");
    let dump = doc.dump().unwrap();
    assert_eq!(
        dump.warnings()
            .iter()
            .filter(|w| w.message().contains("tracked changes"))
            .count(),
        1
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = create(FileFormat::Odt)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        assert_eq!(text(replay.file(), "/body/p[1]"), "First new word here");
    }
}

#[test]
fn one_and_all_review_the_original_selection_and_undo_exactly() {
    let doc = tracked();
    for (action, expected) in [
        ("accept", "First new word here"),
        ("reject", "First o&ld word here"),
    ] {
        let result = review(&doc, "/revision", action);
        assert_eq!(text(&result, "/body/p[1]"), expected);
        assert_eq!(result.query("revision").unwrap().count(), 0);
        let after = String::from_utf8(result.to_bytes().unwrap()).unwrap();
        assert_eq!(after.contains("text:style-name=\"B\""), action == "accept");
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let first = [("action", action)];
            let second = [("revision.action", action)];
            let items = [
                set("/revision[@author=Ada]", &first),
                set("/revision[1]", &second),
            ];
            let commit = doc.batch(&items, mode).unwrap();
            let after = reopen(commit.file());
            assert_eq!(text(&after, "/body/p[1]"), expected);
            assert_eq!(after.query("revision").unwrap().count(), 0);
            let restored = commit.patch().inverse().apply(commit.file()).unwrap();
            assert_eq!(restored.to_bytes().unwrap(), doc.to_bytes().unwrap());
        }
    }
}

#[test]
fn review_crosses_paragraph_and_table_boundaries() {
    let table = r#"<table:table xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" table:name="Grid"><table:table-row><table:table-cell><text:p>cell</text:p></table:table-cell></table:table-row></table:table>"#;
    let changes = CHANGES.replace(
        "<text:p>o&amp;ld</text:p>",
        &format!("<text:p>one</text:p>{table}<text:p>two</text:p>"),
    );
    let doc = document(BOLD, &format!("{changes}{BODY}"));
    let restored = review(&doc, "/revision[1]", "reject");
    assert_eq!(text(&restored, "/body/p[1]"), "First newone");
    assert_eq!(text(&restored, "/body/tbl[1]/tr[1]/tc[1]"), "cell");
    assert_eq!(text(&restored, "/body/p[2]"), "two word here");
    let doc = document(
        BOLD,
        &format!(
            "{CHANGES}{}",
            BODY.replace("/>new<", &format!("/>one</text:p>{table}<text:p>two<"))
        ),
    );
    assert_eq!(text(&doc, "/revision[2]"), "one\ncell\ntwo");
    let result = review(&doc, "/revision[2]", "reject");
    assert_eq!(text(&result, "/body/p[1]"), "First  word here");
    assert_eq!(result.query("table").unwrap().count(), 0);
    assert_eq!(result.query("revision").unwrap().count(), 2);
}

#[test]
fn unknown_keys_warn_and_invalid_or_conflicting_actions_fail() {
    let file = tracked();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let opts = Options::new().mode(mode).unsupported(Unsupported::Warn);
        let mut pairs = [("AuThor", "Jane"), ("Action", "accept")];
        for _ in 0..2 {
            let result = file
                .batch_with(&[set("/revision[1]", &pairs)], &opts)
                .unwrap();
            let ItemResult::Applied(applied) = &result.value()[0] else {
                panic!("review failed")
            };
            assert_eq!(applied.warnings[0].property_wire(), Some("AuThor"));
            assert_eq!(result.file().query("revision").unwrap().count(), 2);
            pairs.reverse();
        }
    }
    for pairs in [
        vec![("action", "other")],
        vec![("action", "reject"), ("revision.action", "accept")],
    ] {
        assert_eq!(
            file.set("/revision", Props::from_wire(pairs))
                .unwrap_err()
                .code(),
            Code::InvalidValue
        );
    }
}

#[test]
fn writer_restores_the_previous_span_style_among_other_changes() {
    let changes = CHANGES.replace("<text:format-change>",r#"<text:format-change xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0" loext:style-name="Earlier">"#);
    let file = document(BOLD, &format!("{changes}{BODY}"));
    let result = review(&file, "/revision", "reject");
    let xml = String::from_utf8(result.to_bytes().unwrap()).unwrap();
    assert!(xml.contains(r#"text:style-name="Earlier">word"#), "{xml}");
}

#[test]
fn writer_inserts_a_table_from_the_body_to_the_next_paragraph() {
    let body = r#"<text:change-start text:change-id="new"/><table:table xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" table:name="Grid"><table:table-row><table:table-cell><text:p>cell</text:p></table:table-cell></table:table-row></table:table><text:p><text:change-end text:change-id="new"/>keep</text:p>"#;
    let file = document("", &format!("{CHANGES}{body}"));
    let result = review(&file, "/revision[2]", "reject");
    assert_eq!(text(&result, "/body/p[1]"), "keep");
    assert_eq!(result.query("table").unwrap().count(), 0);
}

#[test]
fn edits_beside_markers_retain_the_original_range_and_format() {
    let mut file = tracked();
    for (target, value) in [
        ("/body/p[1]/r[1]", "Next "),
        ("/body/p[1]", "Édited longer new word here"),
        ("/body/p[1]", "Édited longer new word elsewhere"),
        ("/body/p[1]", "Édited longer new middle word elsewhere"),
    ] {
        file = reopen(
            &file
                .set(target, Props::from_wire([("text", value)]))
                .unwrap_or_else(|e| panic!("{target} {value} {:?}", std::error::Error::source(&e))),
        );
        assert_eq!(text(&file, "/revision[2]"), "new");
        assert_eq!(text(&file, "/revision[3]"), "word");
        assert!(
            String::from_utf8(file.to_bytes().unwrap())
                .unwrap()
                .contains("text:style-name=\"B\"")
        );
    }
    assert_eq!(
        text(&review(&file, "/revision", "reject"), "/body/p[1]"),
        "Édited longer o&ld middle word elsewhere"
    );
}

#[test]
fn a_rejected_insertion_changes_the_input_of_a_writer_formula() {
    let table = super::flat_table(
        "",
        r#"<table:table-column table:number-columns-repeated="2"/>"#,
        r#"<table:table-row><table:table-cell office:value-type="float" office:value="10"><text:p>1<text:change-start text:change-id="new"/>0<text:change-end text:change-id="new"/></text:p></table:table-cell><table:table-cell table:formula="ooow:&lt;A1&gt;*2" office:value-type="float" office:value="20"><text:p>20</text:p></table:table-cell></table:table-row>"#,
    );
    let xml = String::from_utf8(table.to_bytes().unwrap())
        .unwrap()
        .replace("<office:text>", &format!("<office:text>{CHANGES}"));
    let file = super::open_bytes(xml.into_bytes()).unwrap();
    let a = "/body/tbl[1]/tr[1]/tc[1]";
    let b = "/body/tbl[1]/tr[1]/tc[2]";
    let accepted = review(&file, "/revision[2]", "accept");
    assert_eq!(prop(&accepted, b, "value").as_deref(), Some("20"));
    let rejected = review(&file, "/revision[2]", "reject");
    assert_eq!(text(&rejected, a), "1");
    assert_eq!(prop(&rejected, a, "value"), None);
    assert_eq!(prop(&rejected, b, "value"), None);
    assert!(prop(&rejected, b, "formula").is_some());
}

#[test]
fn protected_changes_keep_their_markers_and_name_the_action() {
    let xml = CHANGES.replace(
        "<text:tracked-changes ",
        r#"<text:tracked-changes text:protection-key="YWJj" "#,
    );
    let file = document(BOLD, &format!("{xml}{BODY}"));
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let opts = Options::new().mode(mode).unsupported(Unsupported::Warn);
        let item = set("/revision", &[("AcTion", "accept")]);
        let result = file.batch_with(&[item], &opts).unwrap();
        let ItemResult::Applied(applied) = &result.value()[0] else {
            panic!("action should be skipped")
        };
        assert_eq!(applied.warnings[0].property_wire(), Some("AcTion"));
        assert_eq!(result.file().to_bytes().unwrap(), file.to_bytes().unwrap());
    }
}

#[test]
fn packaged_review_keeps_manifest_spelling_and_exact_undo() {
    use super::list_regressions::{modify, part};
    let source = modify(&create(FileFormat::Odt).unwrap(), |name, xml| {
        Some(match name {
            "META-INF/manifest.xml" => xml.replace("?><", "?>\n<"),
            "content.xml" => {
                xml.replace("</office:text>", &format!("{CHANGES}{BODY}</office:text>"))
            },
            _ => xml,
        })
    });
    let before = source.to_bytes().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = source
            .batch(
                [
                    set("/body/p[1]", &[("text", "Updated prefix new word here")]),
                    set("/revision", &[("action", "reject")]),
                ],
                mode,
            )
            .unwrap();
        let after = reopen(result.file());
        assert_eq!(text(&after, "/body/p[1]"), "Updated prefix o&ld word here");
        for name in ["styles.xml", "meta.xml", "META-INF/manifest.xml"] {
            assert_eq!(part(&source, name), part(&after, name));
        }
        assert_eq!(
            result
                .patch()
                .inverse()
                .apply(result.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            before
        );
    }
}

#[test]
fn writer_changes_in_notes_with_empty_creators() {
    let file = super::open("odt/note-tracked-changes.fodt");
    assert_eq!(file.query("revision").unwrap().count(), 53);
    assert!(
        file.dump()
            .unwrap()
            .warnings()
            .iter()
            .any(|e| e.message().contains("tracked changes"))
    );
    for action in ["accept", "reject"] {
        let result = review(&file, "/revision", action);
        assert_eq!(result.query("revision").unwrap().count(), 0);
    }
}

#[test]
fn dump_skips_damaged_history_without_reading_its_changes() {
    let doc = document(
        BOLD,
        &format!(
            "{CHANGES}{}",
            BODY.replace("change-id=\"new\"", "change-id=\"unknown\"")
        ),
    );
    assert!(doc.get("/revision[1]").is_err());
    let dump = doc.dump().unwrap();
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.message().contains("tracked changes"))
    );
}

#[test]
fn writer_can_store_a_deletion_as_a_live_range() {
    let file = super::open("../libreoffice-core/sw/qa/uitest/data/redline-autocorrect.fodt");
    assert_eq!(text(&file, "/revision[1]"), "t");
    for (action, expected) in [("accept", "s"), ("reject", "ts")] {
        let result = review(&file, "/revision[1]", action);
        assert_eq!(text(&result, "/body/p[1]"), expected);
        assert_eq!(result.query("revision").unwrap().count(), 0);
    }
}

#[path = "revisions/joined.rs"]
mod joined;
#[path = "revisions/writer.rs"]
mod writer;
