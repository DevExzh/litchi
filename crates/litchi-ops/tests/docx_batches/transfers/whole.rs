//! Range marks on either side of the paragraph break belong to the cut.
use super::super::{XML, bytes_with_xml, main_document_xml};
use super::check;

fn paragraph(text: &str) -> String {
    format!("<w:p><w:r><w:t>{text}</w:t></w:r></w:p>")
}

fn document(body: &str) -> litchi_ops::File {
    let (head, tail) = XML.split_once("<w:body>").unwrap();
    let (_, tail) = tail.split_once("<w:sectPr/>").unwrap();
    let xml = format!("{head}<w:body>{body}<w:sectPr/>{tail}");
    litchi_ops::open_bytes(bytes_with_xml(&xml)).unwrap()
}

fn whole_block(name: &str, extra: &str, reference: &str) {
    let start = format!(r#"<w:{name}Start w:id="4"{extra}/>"#);
    let end = format!(r#"<w:{name}End w:id="4"/>"#);
    let a = paragraph("A");
    let b = paragraph("b");
    let c = paragraph("C");
    let tail = paragraph("end");
    for (inside, following) in [(true, false), (false, false), (true, true), (false, true)] {
        let block = if inside {
            b.replacen("<w:p>", &format!("<w:p>{start}"), 1)
        } else {
            format!("{start}{b}")
        };
        let e = if following {
            c.replacen(
                "<w:p>",
                &format!("<w:p><w:pPr><w:jc w:val=\"left\"/></w:pPr>{end}{reference}"),
                1,
            )
        } else {
            format!(
                "{end}{}",
                c.replacen("<w:p>", &format!("<w:p>{reference}"), 1)
            )
        };
        let file = document(&format!("{a}{block}{e}{tail}"));
        for (command, order) in [
            (
                r#"[{"command":"move","path":"/body/p[2]","before":"/body/p[1]"}]"#,
                "bAC",
            ),
            (
                r#"[{"command":"move","path":"/body/p[2]","after":"/body/p[3]"}]"#,
                "ACb",
            ),
            (
                r#"[{"command":"move","path":"/body/p[2]","after":"/body/p[4]"}]"#,
                "ACb",
            ),
            (
                r#"[{"command":"swap","path":"/body/p[2]","path2":"/body/p[3]"}]"#,
                "ACb",
            ),
            (
                r#"[{"command":"swap","path":"/body/p[1]","path2":"/body/p[2]"}]"#,
                "bAC",
            ),
        ] {
            let edited = check(&file, command);
            let xml = main_document_xml(&edited);
            let pos = |n: &str| {
                xml.find(n)
                    .unwrap_or_else(|| panic!("missing {n} in {xml}"))
            };
            let at = |c| pos(&format!(">{c}</w:t>"));
            let order = order.as_bytes();
            assert!(
                order
                    .windows(2)
                    .all(|p| at(p[0] as char) < at(p[1] as char)),
                "{xml}"
            );
            let left = pos(&format!(":{name}Start"));
            let right = pos(&format!(":{name}End"));
            assert!(left < at('b') && at('b') < right, "{command} {xml}");
            let marked = &xml[left..right];
            assert_eq!(marked.matches("<w:t>").count(), 1, "{xml}");
            if reference.is_empty() {
                assert!(marked.contains("</w:p>"), "lost paragraph mark in {xml}");
            } else {
                assert_eq!(xml.matches("commentReference").count(), 1);
                assert!(
                    pos("commentReference") > right
                        && !xml[right..pos("commentReference")].contains("<w:t>"),
                    "{xml}"
                );
            }
        }
    }
}

#[test]
fn whole_bookmarks_follow_the_block() {
    whole_block("bookmark", r#" w:name="BM""#, "");
}

#[test]
fn whole_permissions_follow_the_block() {
    whole_block("perm", r#" w:edGrp="everyone""#, "");
}

#[test]
fn whole_comments_take_their_reference() {
    whole_block(
        "commentRange",
        "",
        r#"<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="4"/></w:r>"#,
    );
}

#[test]
fn revision_ranges_follow_the_block() {
    for name in [
        "moveFromRange",
        "moveToRange",
        "customXmlInsRange",
        "customXmlDelRange",
        "customXmlMoveFromRange",
        "customXmlMoveToRange",
    ] {
        whole_block(name, r#" w:author="Pat" w:date="2021-01-01T00:00:00Z""#, "");
    }
}

#[test]
fn moving_to_the_surviving_end_of_the_range_pastes_outside() {
    let b = paragraph("b").replace("<w:p>", r#"<w:p><w:bookmarkStart w:id="4" w:name="BM"/>"#);
    let d = paragraph("D").replace("<w:p>", r#"<w:p><w:bookmarkEnd w:id="4"/>"#);
    let file = document(&format!("{}{}{}{}", paragraph("A"), b, paragraph("C"), d));
    for anchor in [r#""after":"/body/p[3]""#, r#""before":"/body/p[4]""#] {
        let json = format!(r#"[{{"command":"move","path":"/body/p[2]",{anchor}}}]"#);
        let xml = main_document_xml(&check(&file, &json));
        assert!(
            xml.find("bookmarkEnd").unwrap() < xml.find(">b</w:t>").unwrap(),
            "{xml}"
        );
    }
}

#[test]
fn nested_boundaries_and_an_adjacent_comment_keep_their_order() {
    let content = format!(
        r#"<w:bookmarkStart w:name="BM" w:id="3"/><w:permStart w:edGrp="everyone" w:id="3"/><w:p><w:commentRangeStart w:id="3"/><w:r><w:t>b</w:t></w:r></w:p><w:bookmarkEnd w:id="3"/><w:permEnd w:id="3"/><w:p><w:commentRangeEnd w:id="3"/><w:r><w:commentReference w:id="3"/></w:r><w:r><w:t>C</w:t></w:r></w:p>{}"#,
        paragraph("last")
    );
    let xml = main_document_xml(&check(
        &document(&content),
        r#"[{"command":"move","path":"/body/p[1]","after":"/body/p[2]"}]"#,
    ));
    let mut rest = xml.as_str();
    for part in [
        ">C</w:t>",
        "bookmarkStart",
        "permStart",
        "commentRangeStart",
        ">b</w:t>",
        "commentRangeEnd",
        "commentReference",
        "</w:p>",
        "bookmarkEnd",
        "permEnd",
        ">last</w:t>",
    ] {
        rest = rest
            .split_once(part)
            .unwrap_or_else(|| panic!("missing {part} in {xml}"))
            .1;
    }
}

#[test]
fn a_whole_bookmark_travels_between_cell_paragraphs() {
    let body = r#"<w:tbl><w:tblGrid><w:gridCol w:w="3200"/></w:tblGrid><w:tr><w:tc><w:p><w:bookmarkStart w:id="1" w:name="Cell"/><w:r><w:t>b</w:t></w:r></w:p><w:bookmarkEnd w:id="1"/><w:p><w:r><w:t>C</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>"#;
    let xml = main_document_xml(&check(
        &document(body),
        r#"[{"command":"move","path":"/body/tbl[1]/tr[1]/tc[1]/p[1]","after":"/body/tbl[1]/tr[1]/tc[1]/p[2]"}]"#,
    ));
    let (_, rest) = xml.split_once(">C</w:t>").unwrap();
    assert!(
        rest.split_once("bookmarkStart")
            .unwrap()
            .1
            .split_once("bookmarkEnd")
            .unwrap()
            .0
            .contains(">b</w:t>"),
        "{xml}"
    );
}

#[test]
fn external_markers_on_empty_paragraphs_and_explicit_end_tags_travel() {
    let cases = [
        (
            r#"<w:bookmarkStart w:id="4" w:name="BM"></w:bookmarkStart>"#,
            "<w:p><w:r><w:t>b</w:t></w:r></w:p>",
        ),
        (r#"<w:bookmarkStart w:id="4" w:name="BM"/>"#, "<w:p/>"),
    ];
    for (open, block) in cases {
        let f = document(&format!(
            r#"{}{open}{block}<w:bookmarkEnd w:id="4"/>{}{}"#,
            paragraph("A"),
            paragraph("C"),
            paragraph("D")
        ));
        let output = check(
            &f,
            r#"[{"command":"move","path":"/body/p[2]","after":"/body/p[3]"}]"#,
        );
        let xml = main_document_xml(&output);
        let start = xml.find("bookmarkStart").unwrap();
        let end = xml.find("bookmarkEnd").unwrap();
        assert!(
            xml.find(">C</w:t>").unwrap() < start
                && start < end
                && end < xml.find(">D</w:t>").unwrap(),
            "{xml}"
        );
        assert!(
            xml[start..end].contains(if block == "<w:p/>" { block } else { ">b</w:t>" }),
            "{xml}"
        );
    }
}

#[test]
fn markers_outside_a_table_do_not_enter_its_grid() {
    let table = r#"<w:tbl><w:tblGrid><w:gridCol w:w="3020"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>One</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#;
    let f = document(&format!(
        r#"{}<w:bookmarkStart w:id="4" w:name="BM"/>{table}<w:bookmarkEnd w:id="4"/>{}{}"#,
        paragraph("A"),
        paragraph("C"),
        paragraph("D")
    ));
    let output = check(
        &f,
        r#"[{"command":"move","path":"/body/tbl[1]","after":"/body/p[2]"}]"#,
    );
    let xml = main_document_xml(&output);
    assert!(
        xml.split_once("bookmarkStart")
            .unwrap()
            .1
            .split_once("bookmarkEnd")
            .unwrap()
            .0
            .contains(table),
        "{xml}"
    );
}

#[test]
fn moving_between_the_same_neighbours_preserves_exterior_markers_byte_for_byte() {
    let start = r#"<w:bookmarkStart w:id="4" w:name="BM"/>"#;
    let end = r#"<w:bookmarkEnd w:id="4"/>"#;
    for block in [
        format!("{start}{}{end}", paragraph("b")),
        format!(
            "{}{end}",
            paragraph("b").replace("<w:p>", &format!("<w:p>{start}"))
        ),
    ] {
        let f = document(&format!("{}{block}{}", paragraph("A"), paragraph("C")));
        for placement in [r#""after":"/body/p[1]""#, r#""before":"/body/p[3]""#] {
            let json = format!(r#"[{{"command":"move","path":"/body/p[2]",{placement}}}]"#);
            let input = super::items(&json);
            let result = f.apply(&input[0]).unwrap();
            assert!(!result.value().changed, "{json}");
            assert_eq!(result.file().to_bytes().unwrap(), f.to_bytes().unwrap());
            for mode in [super::BatchMode::Atomic, super::BatchMode::BestEffort] {
                let result = f.batch(&input, mode).unwrap();
                assert!(!super::applied(&result.value()[0]).changed);
                assert_eq!(result.file().to_bytes().unwrap(), f.to_bytes().unwrap());
            }
        }
    }
}
