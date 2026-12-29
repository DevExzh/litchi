use super::{document_xml, fixture, open, package, reopen, text};
use litchi_ops::{BatchMode, ItemResult, Key, NewNode, Placement};

const A: &str = "/body/tbl[1]/tr[1]/tc[1]/p[1]";
const B: &str = "/body/tbl[1]/tr[1]/tc[2]/p[1]";
const LINK: &str = "/body/p[1]/r[2]";
const CONTROL: &str = "/body/sdt[1]/p[1]";

#[test]
fn swaps_exchange_exact_fragments_even_in_single_paragraph_cells() {
    let commands = litchi_ops::batch::from_bytes(br#"[
        {"command":"swap","path":"/body/tbl[1]/tr[1]/tc[1]/p[1]","path2":"/body/tbl[1]/tr[1]/tc[2]/p[1]"},
        {"command":"swap","path":"/body/tbl[1]/tr[1]/tc[2]/p[1]","path2":"/body/sdt[1]/p[1]"},
        {"command":"swap","path":"/body/p[1]/r[2]","path2":"/body/sdt[1]/p[1]/r[1]"}
    ]"#, &Default::default()).unwrap();
    for eager in [false, true] {
        let file = open(eager, fixture());
        let expected = file
            .swap(A, B)
            .unwrap()
            .swap(B, CONTROL)
            .unwrap()
            .swap(LINK, "/body/sdt[1]/p[1]/r[1]")
            .unwrap();
        let expected_xml = document_xml(&file)
            .replace(">Control<", ">placeholder<")
            .replace(">B1<", ">Control<")
            .replace(">A1<", ">B1<")
            .replace(">link<", ">A1<")
            .replace(">placeholder<", ">link<");
        assert_eq!(document_xml(&expected), expected_xml);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let commit = file.batch(&commands, mode).unwrap();
            assert!(
                commit
                    .value()
                    .iter()
                    .all(|r| matches!(r, ItemResult::Applied(a) if a.changed))
            );
            let saved = reopen(commit.file(), eager);
            assert_eq!(text(&saved, A), "B1");
            assert_eq!(text(&saved, B), "Control");
            assert_eq!(text(&saved, CONTROL), "link");
            assert_eq!(text(&saved, LINK), "A1");
            assert_eq!(document_xml(&saved), expected_xml);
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
    }
}

#[test]
fn run_anchors_keep_their_wrappers_and_skip_comment_marks() {
    let xml = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p>
        <w:r><w:commentReference w:id="3"/></w:r><w:hyperlink w:anchor="here"><w:r><w:t>Link</w:t></w:r></w:hyperlink>
        <w:customXml w:element="x"><w:smartTag w:element="y"><w:r><w:t>One</w:t></w:r><!--keep--><w:r><w:t>Two</w:t></w:r></w:smartTag></w:customXml>
        <w:r><w:t>Tail</w:t></w:r></w:p></w:body></w:document>"#;
    for eager in [false, true] {
        let file = open(eager, package(xml));
        let after = file.swap("/body/p[1]/r[1]", LINK).unwrap();
        assert_eq!(
            document_xml(&after),
            xml.replace(">Link<", ">temp<")
                .replace(">One<", ">Link<")
                .replace(">temp<", ">One<")
        );
        let added = after
            .add(
                "/body/p[1]",
                NewNode::wire("run")
                    .prop(Key::wire("text"), "New")
                    .at(Placement::after(LINK).unwrap()),
            )
            .unwrap();
        assert_eq!(added.path.to_string(), "/body/p[1]/r[3]");
        assert!(document_xml(&added.file).contains(">New</w:t></w:r><!--keep-->"));
        let moved = added
            .file
            .move_to(
                "/body/p[1]/r[3]",
                Placement::before("/body/p[1]/r[1]").unwrap(),
            )
            .unwrap();
        assert!(
            document_xml(&moved)
                .contains(">New</w:t></w:r><w:r><w:t>One</w:t></w:r></w:hyperlink>")
        );
        let removed = moved.remove("/body/p[1]/r[3]").unwrap();
        assert!(
            document_xml(&removed)
                .contains(r#"<w:smartTag w:element="y"><!--keep--><w:r><w:t>Two"#)
        );
        assert_eq!(text(&reopen(&removed, eager), "/body/p[1]/r[4]"), "Tail");
    }
}

#[test]
fn adding_to_a_link_returns_the_paragraph_run_path() {
    let raw = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p>
        <w:r><w:t>First</w:t></w:r><w:hyperlink w:anchor="here"><w:r><w:commentReference w:id="3"/></w:r><w:r><w:t>Link</w:t></w:r></w:hyperlink>
        <w:r><w:t>Tail</w:t></w:r></w:p></w:body></w:document>"#;
    for eager in [false, true] {
        let file = open(eager, package(raw));
        let link = "/body/p[1]/hyperlink[1]";
        let new = || NewNode::wire("run").prop(Key::wire("text"), "New");
        let before = file
            .add(link, new().at(Placement::before(LINK).unwrap()))
            .unwrap();
        assert_eq!(before.path.to_string(), LINK);
        assert!(
            file.add(
                link,
                new().at(Placement::before("/body/p[1]/r[1]").unwrap())
            )
            .is_err()
        );
        let added = file.add(link, new()).unwrap();
        assert_eq!(added.path.to_string(), "/body/p[1]/r[3]");
        assert!(document_xml(&added).contains(">New</w:t></w:r></w:hyperlink>"));
        let first = added.add(link, new().at(Placement::Start)).unwrap();
        assert_eq!(first.path.to_string(), LINK);
        assert_eq!(text(&first, LINK), "New");
        assert_eq!(text(&first, "/body/p[1]/r[5]"), "Tail");
    }
}

#[test]
fn nested_exchanges_keep_complete_fields_and_refuse_split_dependencies() {
    let field = r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>"#;
    let doc = |outer: &str, content: &str| {
        open(
            false,
            package(&format!(
                r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>A</w:t></w:r></w:p>
        <w:sdt>{outer}<w:sdtContent><w:p>{content}</w:p></w:sdtContent></w:sdt></w:body></w:document>"#
            )),
        )
    };
    let original = doc("", field);
    let swap = original.swap(CONTROL, "/body/p[1]").unwrap();
    assert!(document_xml(&swap).contains(&format!("<w:body><w:p>{field}</w:p>")));
    assert!(
        original
            .swap("/body/sdt[1]/p[1]/r[4]", "/body/p[1]/r[1]")
            .is_err()
    );
    for (outer, content) in [
        ("", r#"<w:bookmarkStart w:id="9" w:name="open"/>"#),
        (
            r#"<w:sdtPr><w:lock w:val="contentLocked"/></w:sdtPr>"#,
            "<w:r/>",
        ),
        ("", r#"<w:pPr><w:sectPr/></w:pPr>"#),
    ] {
        assert!(doc(outer, content).swap(CONTROL, "/body/p[1]").is_err());
    }
}

#[test]
fn moving_opaque_runs_cannot_rebind_their_prefix() {
    let doc = open(
        false,
        package(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:x="urn:out"><w:body><w:p>
        <w:r><w:t>One</w:t></w:r><w:customXml xmlns:x="urn:in"><w:r x:flag="1"><w:t>Two</w:t></w:r></w:customXml></w:p></w:body></w:document>"#,
        ),
    );
    let first = "/body/p[1]/r[1]";
    assert!(doc.swap(first, LINK).is_err());
    assert!(
        doc.move_to(LINK, Placement::before(first).unwrap())
            .is_err()
    );
}

#[test]
fn unused_wrapper_prefixes_do_not_prevent_moving_plain_text() {
    let xml = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>text</w:t></w:r><w:customXml xmlns:x="urn:extra"><w:r><w:t>Two</w:t></w:r></w:customXml></w:p></w:body></w:document>"#;
    let doc = open(false, package(xml));
    let first = "/body/p[1]/r[1]";
    assert_eq!(text(&doc.swap(first, LINK).unwrap(), first), "Two");
    let moved = doc.move_to(first, Placement::after(LINK).unwrap()).unwrap();
    assert!(document_xml(&moved).contains(">text</w:t></w:r></w:customXml>"));
}
