#[path = "tracked/set.rs"]
mod set;

#[path = "tracked/table.rs"]
mod table;

#[path = "tracked/deletion.rs"]
mod deletion;

use super::bytes_with_xml;
use litchi_ops::{File, Key, NewNode, Placement, Props};
use std::io::{Cursor, Read as _};

fn open(body: &str) -> File {
    let xml = format!(
        r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>{body}<w:sectPr/></w:body></w:document>"#
    );
    litchi_ops::open_bytes(bytes_with_xml(&xml)).unwrap()
}

fn xml(file: &File) -> String {
    let mut x = String::new();
    let mut archive = zip::ZipArchive::new(Cursor::new(file.to_bytes().unwrap())).unwrap();
    archive
        .by_name("word/document.xml")
        .unwrap()
        .read_to_string(&mut x)
        .unwrap();
    x
}

fn tracked() -> NewNode<'static> {
    NewNode::wire("paragraph")
        .prop(Key::wire("text"), "NEW")
        .prop(Key::wire("revision.author"), "Ada")
}

fn reject(f: &File, selector: &str) -> File {
    f.set(selector, Props::from_wire([("action", "reject")]))
        .unwrap()
}

fn check_end(f: &File, expected: usize) {
    let x = xml(f);
    let last = x.rsplit_once("<w:p>").unwrap().1;
    assert!(
        !last.contains("<w:rPr><w:ins") && !last.contains("<w:rPr xmlns:w="),
        "{last}"
    );
    for selector in ["/revision[@author=Ada]", "/revision"] {
        let result = reject(f, selector);
        assert_eq!(result.query("p").unwrap().count(), expected);
        assert!(!xml(&result).contains("Heading1"));
        assert!(!result.text().unwrap().contains("NEW"));
    }
}

#[test]
fn range_ends_do_not_take_a_paragraph_break() {
    for marker in [
        r#"<w:bookmarkEnd w:id="5"/>"#,
        r#"<w:permEnd w:id="2"/>"#,
        r#"<w:commentRangeEnd w:id="3"/>"#,
    ] {
        let source = open(&format!(r#"<w:p><w:r><w:t>old</w:t></w:r></w:p>{marker}"#));
        let node = tracked()
            .prop(Key::wire("style"), "Heading1")
            .at(Placement::after("/body/p[1]").unwrap());
        let file = source.add("/body", node).unwrap().file;
        check_end(&file, 1);
        assert!(xml(&reject(&file, "/revision")).contains(marker));
    }
}

#[test]
fn initial_paragraph_restores_the_blank_story() {
    let source = litchi_ops::create(litchi_core::FileFormat::Docx).unwrap();
    let file = source
        .add("/body", tracked().prop(Key::wire("style"), "Heading1"))
        .unwrap()
        .file;
    check_end(&file, 1);
    assert_eq!(file.query("revision[@type=ins]").unwrap().count(), 1);
}

#[test]
fn preexisting_terminal_insertion_does_not_capture_the_new_break() {
    let source = open(
        r#"<w:p/><w:p><w:pPr><w:rPr><w:ins w:id="12" w:author="Ben"/></w:rPr></w:pPr><w:ins w:id="13" w:author="Ben"><w:r><w:t>old</w:t></w:r></w:ins></w:p>"#,
    );
    let file = source
        .add("/body", tracked().prop(Key::wire("style"), "Heading1"))
        .unwrap()
        .file;
    check_end(&file, 2);
    assert_eq!(
        reject(&file, "/revision[@author=Ada]").text().unwrap(),
        source.text().unwrap()
    );
    assert_eq!(
        reject(&file, "/revision").text().unwrap(),
        reject(&source, "/revision").text().unwrap()
    );
}

#[test]
fn unsupported_story_names_the_tracking_key_and_supported_location() {
    let file = open(
        "<w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl><w:sdt><w:sdtPr/><w:sdtContent><w:p/></w:sdtContent></w:sdt>",
    );
    for target in ["/body/tbl[1]/tr[1]/tc[1]", "/body/sdt[1]"] {
        let err = file
            .add(target, tracked())
            .expect_err("nested tracked paragraph");
        assert_eq!(err.property_wire(), Some("revision.author"));
        assert!(err.message().contains("body"), "{err}");
    }
}

#[test]
fn warn_never_turns_a_deletion_into_an_insertion() {
    use litchi_ops::{
        BatchItem, BatchMode, ItemResult,
        batch::{Options, Unsupported},
    };
    let file =
        open(r#"<w:p><w:ins w:id="3" w:author="Bob"><w:r><w:t>old</w:t></w:r></w:ins></w:p>"#);
    for keys in [
        vec![("Revision.Type", "del"), ("revision.author", "Ada")],
        vec![("revision.author", "Ada"), ("Revision.Type", "del")],
        vec![("Revision.ID", "3")],
    ] {
        let mut item = BatchItem::new("add");
        item.parent = Some("/body".into());
        item.kind = Some("paragraph".into());
        item.props = Some(Props::from_wire(keys.iter().copied()).with(Key::wire("text"), "NEW"));
        let plain = file
            .add(
                "/body",
                NewNode::wire("paragraph").prop(Key::wire("text"), "NEW"),
            )
            .unwrap()
            .file;
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
            let result = file.batch_with([&item], &options).unwrap();
            assert_eq!(xml(result.file()), xml(&plain));
            let ItemResult::Applied(done) = &result.value()[0] else {
                panic!("expected the main warning fallback")
            };
            for (key, _) in &keys {
                assert!(
                    done.warnings
                        .iter()
                        .any(|e| e.property_wire() == Some(*key)
                            && e.message().contains("untracked"))
                );
            }
        }
    }
}

#[test]
fn an_unrepresentable_word_date_is_named() {
    let file = open("<w:p/>");
    let err = file
        .add(
            "/body",
            tracked().prop(Key::wire("Revision.Date"), "0001-01-01T00:00:00Z"),
        )
        .expect_err("Word changes this date");
    assert_eq!(err.code(), litchi_ops::Code::UnsupportedProperty);
    assert_eq!(err.property_wire(), Some("Revision.Date"));
}

#[test]
fn appending_preserves_mark_formatting() {
    for pr in [
        "<w:rPr/>",
        r#"<w:rPr><w:b/><w:sz w:val="24"/><w:lang w:val="en-US"/></w:rPr>"#,
    ] {
        let file = open(&format!(
            r#"<w:p><w:pPr><w:jc w:val="right"/>{pr}</w:pPr><w:r><w:t>old</w:t></w:r></w:p>"#
        ));
        let added = file.add("/body", tracked()).unwrap().file;
        for selector in ["/revision", "/revision[@author=Ada]"] {
            let back = reject(&added, selector);
            let restored = xml(&back);
            assert!(restored.contains(r#"w:val="right""#));
            if pr.contains("w:b") {
                assert!(
                    restored.contains("<w:b/>")
                        && restored.contains("en-US")
                        && restored.contains("24"),
                    "{restored}"
                );
            }
            assert_eq!(back.query("revision").unwrap().count(), 0);
        }
        let accepted = added
            .set("/revision", Props::from_wire([("action", "accept")]))
            .unwrap();
        let body = xml(&accepted);
        let last = body.rsplit_once("<w:p>").unwrap().1;
        assert!(!last.contains("w:jc"));
        assert_eq!(last.contains("en-US"), pr.contains("en-US"));
        assert!(!xml(&added).contains("rPrChange"));
        assert!(!last.rsplit("</w:pPr>").next().unwrap().contains("en-US"));
    }
}

#[test]
fn a_tracked_heading_can_be_followed_by_a_tracked_body_paragraph() {
    for original in [
        "",
        r#"<w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:t>old</w:t></w:r></w:p>"#,
    ] {
        let start = open(original);
        let heading = start
            .add("/body", tracked().prop(Key::wire("style"), "Heading1"))
            .unwrap()
            .file;
        let after = heading.add("/body", tracked()).unwrap().file;
        for selector in ["/revision", "/revision[@author=Ada]"] {
            let back = reject(&after, selector);
            assert_eq!(back.query("p").unwrap().count(), 1);
            let x = xml(&back);
            assert!(!x.contains("Heading1") && !x.contains("NEW"));
            assert_eq!(x.contains("right"), !original.is_empty());
        }
    }
}

#[test]
fn a_numbering_insertion_does_not_belong_to_the_paragraph_mark() {
    for props in [
        r#"<w:rPr/><w:numPr><w:ins w:id="5" w:author="Sam"/></w:numPr>"#,
        r#"<w:numPr><w:ins w:id="5" w:author="Sam"/></w:numPr>"#,
        "<w:rPr><w:b/></w:rPr><w:rPr/>",
    ] {
        let file = open(&format!("<w:p><w:pPr>{props}</w:pPr></w:p>"));
        let err = file
            .add("/body", tracked())
            .expect_err("ambiguous or pending formatting");
        assert_eq!(err.property_wire(), Some("revision.author"));
    }
}

#[test]
fn warning_fallback_does_not_hide_duplicate_keys_or_invalid_dates() {
    use litchi_ops::{
        BatchItem, Code,
        batch::{Options, Unsupported},
    };
    let file = open("<w:p/>");
    for other in [("revision.date", "later"), ("Revision.Type", "ins")] {
        for keys in [
            [other, ("revision.type", "del")],
            [("revision.type", "del"), other],
        ] {
            let mut item = BatchItem::new("add");
            item.parent = Some("/body".into());
            item.kind = Some("paragraph".into());
            item.props = Some(Props::from_wire(keys).with(Key::wire("text"), "NEW"));
            let err = file
                .apply_with(&item, &Options::new().unsupported(Unsupported::Warn))
                .unwrap_err();
            assert_eq!(err.code(), Code::InvalidValue);
        }
    }
}

#[test]
fn word_history_uses_the_qualified_author_regardless_of_attribute_order() {
    let file = open(
        r#"<w:p><w:pPr><w:pStyle w:val="Heading1"/><w:pPrChange w:id="54" w:date="2026-01-01T00:00:00Z" w:author="A&#100;a"><w:pPr><w:jc w:val="right"/></w:pPr></w:pPrChange></w:pPr><w:r><w:t>old</w:t></w:r></w:p>"#,
    );
    let after = file.add("/body", tracked()).unwrap().file;
    for selector in ["/revision", "/revision[@author=Ada]"] {
        let back = reject(&after, selector);
        let restored = xml(&back);
        assert!(restored.contains("right") && !restored.contains("Heading1"));
    }
}

#[test]
fn mark_properties_retain_local_word_bindings() {
    for owner in ["p", "pPr"] {
        let markup = "<w:p><w:pPr><w:rPr><local:b/></w:rPr></w:pPr><w:r><w:t>old</w:t></w:r></w:p>";
        let source=open(&markup.replace(&format!("<w:{owner}>"),&format!(r#"<w:{owner} xmlns:local="http://schemas.openxmlformats.org/wordprocessingml/2006/main">"#)));
        let appended = source.add("/body", tracked()).unwrap().file;
        let result = xml(&reject(&appended, "/revision"));
        assert!(
            result.contains("<local:b/>") && result.contains("xmlns:local="),
            "{result}"
        );
    }
}

#[test]
fn repeated_appends_share_one_edit_after_a_formatted_mark() {
    use litchi_ops::{BatchItem, BatchMode};
    let file = open(
        r#"<w:p><w:pPr><w:jc w:val="right"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:t>old</w:t></w:r></w:p>"#,
    );
    let mut item = BatchItem::new("add");
    item.parent = Some("/body".into());
    item.kind = Some("paragraph".into());
    item.props = Some(Props::from_wire([
        ("revision.author", "Ada"),
        ("text", "NEW"),
    ]));
    let mut expected = file.clone();
    for _ in 0..3 {
        expected = expected.apply(&item).unwrap().file().clone();
    }
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let actual = file.batch([&item, &item, &item], mode).unwrap();
        assert_eq!(actual.diagnostics().commits(), 1);
        assert_eq!(xml(actual.file()), xml(&expected));
        let rejected = reject(actual.file(), "/revision");
        assert_eq!(rejected.text().unwrap(), file.text().unwrap());
        assert!(xml(&rejected).contains("right"));
    }
}
