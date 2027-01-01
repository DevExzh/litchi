//! Cutting a paragraph leaves partial ranges anchored to the remaining content.
use super::super::{XML, bytes_with_xml, main_document_xml};
use super::{BatchMode, Code, check, failed, items};

#[test]
fn split_bookmarks_and_permissions_stay_at_the_cut() {
    for (start, end, attr) in [
        ("bookmarkStart", "bookmarkEnd", r#"w:name="test""#),
        ("permStart", "permEnd", r#"w:edGrp="everyone""#),
    ] {
        let xml = XML
            .replace(
                "FIRST_PRIVATE</w:t></w:r>",
                &format!(r#"FIRST_PRIVATE</w:t></w:r><w:{start} w:id="23" {attr}/>"#),
            )
            .replace(
                "second</w:t></w:r>",
                &format!(r#"second</w:t></w:r><w:{end} w:id="23"/>"#),
            )
            .replace(
                "<w:sectPr/>",
                "<w:p><w:r><w:t>last</w:t></w:r></w:p><w:sectPr/>",
            );
        let source = litchi_ops::open_bytes(bytes_with_xml(&xml)).unwrap();
        for placement in [
            r#""index":0"#,
            r#""before":"/body/p[2]""#,
            r#""after":"/body/p[1]""#,
        ] {
            let json = format!(r#"[{{"command":"move","path":"/body/p[1]",{placement}}}]"#);
            let edit = source.apply(&items(&json)[0]).unwrap();
            assert!(!edit.value().changed);
            assert_eq!(source.to_bytes().unwrap(), edit.file().to_bytes().unwrap());
        }
        let chain = items(
            r#"[
             {"command":"move","path":"/body/p[1]","index":2},
             {"command":"move","path":"/body/p[2]","index":1}
        ]"#,
        );
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let commit = source.batch(&chain, mode).unwrap();
            assert!(super::applied(&commit.value()[0]).changed);
            assert!(!super::applied(&commit.value()[1]).changed);
        }
        for command in [
            r#"[{"command":"move","path":"/body/p[1]","after":"/body/p[3]"}]"#,
            r#"[{"command":"swap","path":"/body/p[1]","path2":"/body/p[3]"}]"#,
            r#"[{"command":"move","path":"/body/p[1]","index":2}]"#,
        ] {
            let copy = check(&source, command);
            let xml = main_document_xml(&copy);
            let pos = |s| xml.find(s).unwrap();
            assert!(pos("last") < pos("FIRST_PRIVATE"), "{xml}");
            assert!(
                pos(start) < pos("second")
                    && pos("second") < pos(end)
                    && pos(end) < pos("FIRST_PRIVATE"),
                "{xml}"
            );
        }
    }
}

#[test]
fn cutting_the_comment_end_moves_its_reference_and_collapses_the_range() {
    let xml = XML
        .replace("<w:body><w:p>", r#"<w:body><w:p><w:commentRangeStart w:id="7"/>"#)
        .replace("</w:p><w:sectPr/>", r#"<w:commentRangeEnd w:id="7"/><w:r><w:commentReference w:id="7"/></w:r></w:p><w:sectPr/>"#);
    let file = litchi_ops::open_bytes(bytes_with_xml(&xml)).unwrap();
    let moved = check(
        &file,
        r#"[{"command":"move","path":"/body/p[2]","before":"/body/p[1]"}]"#,
    );
    let result = main_document_xml(&moved);
    let mut cursor = 0;
    for marker in [
        "second",
        "commentRangeStart",
        "commentRangeEnd",
        "commentReference",
        "FIRST_PRIVATE",
    ] {
        cursor += result[cursor..].find(marker).unwrap();
    }
}

#[test]
fn unsafe_range_moves_name_the_obstacle_and_discard_the_override() {
    let xml = XML
        .replace("<w:body><w:p>", r#"<w:body><w:p><w:bookmarkStart w:name="Kept" w:id="3" w:colFirst="0" w:colLast="1"/>"#)
        .replace("</w:p><w:sectPr/>",r#"<w:bookmarkEnd w:id="3"/></w:p><w:sectPr/>"#);
    let file = litchi_ops::open_bytes(bytes_with_xml(&xml)).unwrap();
    let input = items(
        r#"[{"command":"move","path":"/body/p[1]","after":"/body/p[2]","props":{"align":"center"}}]"#,
    );
    let error = file.apply(&input[0]).unwrap_err();
    assert!(error.to_string().contains("bookmark"), "{error}");
    let commit = file.batch(input, BatchMode::BestEffort).unwrap();
    failed(&commit.value()[0], 0, Code::UnsupportedCapability);
    assert_eq!(file.to_bytes().unwrap(), commit.file().to_bytes().unwrap());
}

#[test]
fn tables_exchange_complete_comments_and_note_references_with_body_blocks() {
    use super::{content, parts};
    let real =
        include_bytes!("../../../../../test-data/microsoft-office/word/word-text-structure.docx");
    for (file, p, n) in [
        (super::open(false).batch(items(r#"[
            {"command":"add","parent":"/body/p[1]","type":"comment","props":{"author":"Sam","text":"Check"}},
            {"command":"add","parent":"/body/p[2]","type":"footnote","props":{"text":"Note"}}
        ]"#),BatchMode::Atomic).unwrap().into_file(),1,2),
        (litchi_ops::open_bytes(real.as_slice()).unwrap(),5,12),
    ] {
        let title = content(&file, &format!("/body/p[{p}]"));
        let source = check(&file, &format!(r#"[
            {{"command":"add","parent":"/body","type":"table","props":{{"rows":1,"cols":1,"data":"first"}}}},
            {{"command":"add","parent":"/body","type":"p","props":{{"text":"separator"}}}},
            {{"command":"add","parent":"/body","type":"table","props":{{"rows":1,"cols":1,"data":"second"}}}},
            {{"command":"move","path":"/body/p[{n}]","to":"/body/tbl[1]/tr[1]/tc[1]"}},
            {{"command":"move","path":"/body/p[{p}]","to":"/body/tbl[2]/tr[1]/tc[1]"}}
        ]"#));
        let swapped = check(&source, r#"[{"command":"swap","path":"/body/tbl[1]","path2":"/body/tbl[2]"}]"#);
        assert_eq!(content(&swapped, "/body/tbl[1]/tr[1]/tc[1]/p[2]"), title);
        let xml = main_document_xml(&swapped);
        let (first, second) = xml.split_once("separator").unwrap();
        assert!(first.contains("commentRangeStart") && first.contains("commentReference"));
        assert!(second.contains("footnoteReference"));
        let before = parts(&source);
        for (name, bytes) in parts(&swapped) {
            if name != "word/document.xml" {
                assert_eq!(bytes, before[&name], "{name}");
            }
        }
        let cmd = r#"[{"command":"swap","path":"/body/tbl[1]","path2":"/body/tbl[1]/tr[1]/tc[1]/p[2]"}]"#;
        assert!(source.apply(&items(cmd)[0]).unwrap_err().message().contains("outside"));
    }
}

#[test]
fn unchanged_words_stay_beside_retained_objects() {
    for mark in [
        r#"<w:r><w:footnoteReference w:id="3"/></w:r>"#,
        r#"<w:r><w:endnoteReference w:id="3"/></w:r>"#,
        r#"<w:r><w:commentReference w:id="3"/></w:r>"#,
        r#"<w:bookmarkStart w:name="Here" w:id="3"/><w:bookmarkEnd w:id="3"/>"#,
        r#"<w:r><w:pict><v:rect xmlns:v="urn:schemas-microsoft-com:vml" id="A"/></w:pict></w:r>"#,
        r#"<w:r><w:drawing/></w:r>"#,
        r#"<w:proofErr w:type="spellStart"/>"#,
    ] {
        let xml = XML
            .replace("FIRST_PRIVATE", "where ")
            .replace("tail", "is a number")
            .replace("</w:r><w:r>", &format!("</w:r>{mark}<w:r>"));
        let file = litchi_ops::open_bytes(bytes_with_xml(&xml)).unwrap();
        let original = file.to_bytes().unwrap();
        let equal = file
            .set(
                "/body/p[1]",
                litchi_ops::props! {litchi_ops::Key::wire("text") => "where is a number"},
            )
            .unwrap();
        assert_eq!(equal.to_bytes().unwrap(), original);
        for (replacement, left, right) in [
            ("and where is a number", "and where ", "is a number"),
            ("où is a number", "où ", "is a number"),
            ("where is a digit", "where ", "is a digit"),
        ] {
            for rev in [
                "",
                r#","revision.author":"Ada","revision.date":"2026-05-25T10:20:00Z""#,
            ] {
                let edited = check(
                    &file,
                    &format!(
                        r#"[{{"command":"set","path":"/body/p[1]","props":{{"text":"{replacement}"{rev}}}}}]"#
                    ),
                );
                let xml = main_document_xml(&edited);
                let (a, b) = xml.split_once(mark).unwrap_or_else(|| panic!("{xml}"));
                assert!(a.contains(&format!(">{left}</w:t>")), "{xml}");
                assert!(b.contains(&format!(">{right}</w:t>")), "{xml}");
            }
        }
    }
}
