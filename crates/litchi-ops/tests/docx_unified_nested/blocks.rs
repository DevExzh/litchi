use super::{document_xml, open, package, reopen, text};
use litchi_ops::{BatchMode, ItemResult, Key, NewNode, Placement, props};

fn document(blocks: &str) -> Vec<u8> {
    package(&format!(
        r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>{blocks}<w:sectPr/></w:body></w:document>"#
    ))
}

fn paragraph(text: &str) -> String {
    format!("<w:p><w:r><w:t>{text}</w:t></w:r></w:p>")
}

fn custom(content: &str) -> String {
    format!(r#"<w:customXml w:element="tag"><w:customXmlPr/>{content}</w:customXml>"#)
}

fn control(content: &str) -> String {
    format!("<w:sdt><w:sdtPr/><w:sdtContent>{content}</w:sdtContent></w:sdt>")
}

#[test]
fn wrapped_blocks_have_distinct_physical_parents_and_visible_paths() {
    let content = format!(
        "{}{}{}",
        paragraph("First"),
        paragraph("Second"),
        paragraph("Third")
    );
    let wrapped = custom(&format!("{}{}", paragraph("Before"), custom(&content)));
    let xml = format!("<w:customXml/>{wrapped}{}", paragraph("After"));
    for eager in [false, true] {
        let file = open(eager, document(&xml));
        let added = file
            .add(
                "/body",
                NewNode::wire("paragraph")
                    .at(Placement::before("/body/p[3]").unwrap())
                    .prop(Key::wire("text"), "New"),
            )
            .unwrap();
        assert_eq!(added.path.to_string(), "/body/p[3]");
        assert_eq!(text(&added, "/body/p[3]"), "New");
        let inserted = document_xml(&added);
        let inserted = inserted
            .split_once(&paragraph("First"))
            .unwrap()
            .1
            .split_once(&paragraph("Second"))
            .unwrap()
            .0;
        let moved = added
            .move_to("/body/p[2]", Placement::after("/body/p[5]").unwrap())
            .unwrap();
        let swapped = moved.swap("/body/p[2]", "/body/p[6]").unwrap();
        let removed = swapped.remove("/body/p[3]").unwrap();
        let expected = format!(
            "{}{}{}",
            paragraph("After"),
            paragraph("Third"),
            paragraph("First")
        );
        let xml = document_xml(&file)
            .replace(&paragraph("After"), inserted)
            .replace(&content, &expected);
        assert_eq!(document_xml(&reopen(&removed, eager)), xml);
        let changed = removed
            .set("/body/p[2]", props! {Key::wire("text")=>"Changed"})
            .unwrap();
        assert_eq!(text(&changed, "/body/p[2]"), "Changed");
        assert_eq!(text(&changed, "/body/p[5]"), "New");
    }
}

#[test]
fn row_and_cell_wrappers_keep_their_content_during_block_edits() {
    let edits = litchi_ops::batch::from_bytes(br#"[
        {"command":"add","parent":"/body/tbl[1]/tr[1]/tc[1]","type":"paragraph","props":{"text":"Extra"}},
        {"command":"move","path":"/body/tbl[1]/tr[1]/tc[1]/p[1]","after":"/body/tbl[1]/tr[1]/tc[1]/p[2]"},
        {"command":"swap","path":"/body/tbl[1]/tr[1]/tc[1]/p[1]","path2":"/body/p[1]"},
        {"command":"set","path":"/body/tbl[1]/tr[1]/tc[1]/p[2]/r[1]","props":{"text":"Changed"}},
        {"command":"add","parent":"/body/tbl[1]/tr[1]/tc[1]/p[2]","type":"run","props":{"text":"!"}},
        {"command":"remove","path":"/body/tbl[1]/tr[1]/tc[1]/p[3]"}
    ]"#, &Default::default()).unwrap();
    type Wrap = fn(&str) -> String;
    let wrappers: [(Wrap, Wrap); 2] = [(custom, control), (control, custom)];
    for (row, cell) in wrappers {
        let tr = format!(
            "<w:tr>{} <w:tc>{}</w:tc></w:tr>",
            cell(&format!(
                "<w:tc>{}{}</w:tc>",
                paragraph("One"),
                paragraph("Two")
            )),
            paragraph("Next")
        );
        let table = format!(
            "<w:tbl><w:tblGrid><w:gridCol/><w:gridCol/></w:tblGrid>{}{tr}</w:tbl>",
            row(&tr)
        );
        let input = document(&format!("{}{}", paragraph("Outside"), table));
        for eager in [false, true] {
            let file = open(eager, input.clone());
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let result = file.batch(&edits, mode).unwrap();
                for item in result.value() {
                    assert!(
                        matches!(item,ItemResult::Applied(a) if a.changed),
                        "{item:?}"
                    );
                }
                let after = reopen(result.file(), eager);
                assert_eq!(text(&after, "/body/p[1]"), "Two");
                assert_eq!(text(&after, "/body/tbl[1]/tr[1]/tc[1]/p[1]"), "Outside");
                assert_eq!(text(&after, "/body/tbl[1]/tr[1]/tc[1]/p[2]"), "Changed!");
                assert!(document_xml(&after).contains(&tr));
                assert_eq!(
                    result
                        .patch()
                        .inverse()
                        .apply(result.file())
                        .unwrap()
                        .to_bytes()
                        .unwrap(),
                    file.to_bytes().unwrap()
                );
            }
        }
    }
}

#[test]
fn locks_and_open_ranges_do_not_spill_across_wrapped_siblings() {
    let row = format!("<w:tr><w:tc>{}</w:tc></w:tr>", paragraph("Inside"));
    let locked = control(&row).replace(
        "<w:sdtPr/>",
        r#"<w:sdtPr><w:lock w:val="contentLocked"/></w:sdtPr>"#,
    );
    let doc = format!(r#"<w:tbl><w:tblGrid><w:gridCol/></w:tblGrid>{locked}{row}</w:tbl>"#);
    let file = open(false, document(&doc));
    let first = "/body/tbl[1]/tr[1]/tc[1]/p[1]";
    let second = "/body/tbl[1]/tr[2]/tc[1]/p[1]";
    assert!(file.swap(first, second).is_err());
    assert!(file.set(first, props! {Key::wire("text")=>"Bad"}).is_err());
    let changed = file
        .set(second, props! {Key::wire("text")=>"Changed"})
        .unwrap();
    assert_eq!(text(&changed, first), "Inside");
    assert_eq!(text(&changed, second), "Changed");

    let marked = custom(r#"<w:p><w:bookmarkStart w:id="7" w:name="here"/></w:p>"#);
    let file = open(false, document(&format!("{marked}{}", paragraph("Other"))));
    assert!(file.remove("/body/p[1]").is_err());
    assert!(file.swap("/body/p[1]", "/body/p[2]").is_err());
    assert!(
        file.move_to("/body/p[1]", Placement::after("/body/p[2]").unwrap())
            .is_err()
    );
}

#[test]
fn the_last_cell_paragraph_counts_across_custom_xml_wrappers() {
    let path = "/body/tbl[1]/tr[1]/tc[1]/p[1]";
    let cell = custom(&paragraph("Only"));
    let file = open(
        false,
        document(&format!(
            "<w:tbl><w:tblGrid><w:gridCol/></w:tblGrid><w:tr><w:tc>{cell}</w:tc></w:tr></w:tbl>{}",
            paragraph("Outside")
        )),
    );
    assert!(file.remove(path).is_err());
    assert!(
        file.move_to(path, Placement::after("/body/p[1]").unwrap())
            .is_err()
    );
    let added = file
        .add(
            "/body/tbl[1]/tr[1]/tc[1]",
            NewNode::wire("paragraph").prop(Key::wire("text"), "New"),
        )
        .unwrap();
    assert_eq!(text(&added.remove(path).unwrap(), path), "New");
}

#[test]
fn moving_a_wrapped_block_cannot_rebind_an_inherited_namespace() {
    let file = open(
        false,
        document(
            r#"<w:customXml xmlns:x="urn:inner"><w:p x:keep="yes"/></w:customXml><w:customXml xmlns:x="urn:outer"><w:p/></w:customXml>"#,
        ),
    );
    let after = Placement::after("/body/p[2]").unwrap();
    assert!(file.move_to("/body/p[1]", after).is_err());
}

#[test]
fn wrapped_grid_positions_skip_inner_tables_and_keep_the_actual_target() {
    let xml = document(
        r#"<w:tbl><w:tblGrid><w:gridCol/></w:tblGrid>
        <w:customXml><w:tr><w:tc><w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl><w:p/></w:tc></w:tr></w:customXml>
        <w:tr><w:tc><w:p><w:r><w:t>Actual</w:t></w:r></w:p></w:tc></w:tr>
        </w:tbl>"#,
    );
    let file = open(false, xml);
    let target = "/body/tbl[1]/tr[2]/tc[1]/p[1]";
    let changed = file
        .set(target, props! {Key::wire("text") => "New"})
        .unwrap();
    assert_eq!(
        document_xml(&changed),
        document_xml(&file).replace(">Actual<", ">New<")
    );
}

#[test]
fn a_move_into_a_locked_control_leaves_both_owners_intact() {
    let locked = control(&paragraph("Locked")).replace(
        "<w:sdtPr/>",
        r#"<w:sdtPr><w:lock w:val="contentLocked"/></w:sdtPr>"#,
    );
    for source in [paragraph("Plain"), custom(&paragraph("Wrapped"))] {
        let file = open(false, document(&format!("{source}{locked}")));
        for dest in [
            Placement::after("/body/sdt[1]/p[1]").unwrap(),
            Placement::inside("/body/sdt[1]").unwrap(),
        ] {
            assert!(file.move_to("/body/p[1]", dest).is_err());
        }
    }
}
