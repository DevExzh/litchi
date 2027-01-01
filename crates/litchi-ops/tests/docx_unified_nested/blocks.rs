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

const CELL: &str = "/body/tbl[1]/tr[1]/tc[1]";

fn table(content: &str) -> String {
    format!("<w:tbl><w:tblGrid><w:gridCol/></w:tblGrid><w:tr><w:tc>{content}</w:tc></w:tr></w:tbl>")
}

#[test]
fn tables_inserted_or_moved_to_cell_ends_get_a_paragraph_and_exact_undo() {
    let inner = table(&paragraph("Inside"));
    let commands = litchi_ops::batch::from_bytes(br#"[
        {"command":"add","parent":"/body/tbl[1]/tr[1]/tc[1]","type":"table","props":{"rows":"1","cols":"1"}},
        {"command":"move","path":"/body/tbl[2]","to":"/body/tbl[1]/tr[1]/tc[1]"}
    ]"#, &Default::default()).unwrap();
    let plain = table(&paragraph("First"));
    let row = plain
        .replace("<w:tr>", "<w:customXml><w:tr>")
        .replace("</w:tr>", "</w:tr></w:customXml>");
    let cell = plain
        .replace("<w:tc>", "<w:sdt><w:sdtContent><w:tc>")
        .replace("</w:tc>", "</w:tc></w:sdtContent></w:sdt>");
    for outer in [plain, row, cell] {
        for eager in [false, true] {
            let file = open(eager, document(&format!("{outer}{inner}")));
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let result = file.batch(&commands, mode).unwrap();
                assert!(
                    result
                        .value()
                        .iter()
                        .all(|i| matches!(i,ItemResult::Applied(a) if a.changed))
                );
                let saved = reopen(result.file(), eager);
                let xml = document_xml(&saved);
                assert_eq!(xml.matches("</w:tbl><w:p/>").count(), 2, "{xml}");
                assert_eq!(
                    text(&saved, &format!("{CELL}/tbl[2]/tr[1]/tc[1]/p[1]")),
                    "Inside"
                );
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
fn removing_or_moving_the_last_paragraph_cannot_expose_a_nested_table() {
    let inner = table(&paragraph("Inside"));
    let last = format!("{inner}{}", paragraph("Last"));
    for (tail, path) in [
        (last.clone(), "p[2]"),
        (custom(&last), "p[2]"),
        (control(&last), "sdt[1]/p[1]"),
        (format!("{inner}{}", control(&paragraph("Last"))), "sdt[1]"),
    ] {
        let body = table(&format!("{}{tail}", paragraph("First")));
        let file = open(false, document(&format!("{body}{}", paragraph("Outside"))));
        let target = format!("{CELL}/{path}");
        let before = document_xml(&file);
        let first = format!("{CELL}/p[1]");
        for error in [
            file.remove(target.as_str()).unwrap_err(),
            file.move_to(target.as_str(), Placement::after("/body/p[1]").unwrap())
                .unwrap_err(),
        ] {
            assert!(error.message().contains("end with a paragraph"), "{error}");
        }
        match file.move_to(target.as_str(), Placement::before(first.as_str()).unwrap()) {
            Err(error) => assert!(error.message().contains("end with a paragraph"), "{error}"),
            Ok(moved) => assert!(document_xml(&moved).contains("</w:tbl><w:p/></w:tc>")),
        }
        assert_eq!(document_xml(&file), before);
    }
}

#[test]
fn a_table_before_a_wrapped_paragraph_needs_no_extra_paragraph() {
    let content = custom(&format!("{}{}", paragraph("A"), paragraph("B")));
    let body = table(&content);
    let file = open(
        false,
        document(&format!("{body}{}", table(&paragraph("Inner")))),
    );
    let first = format!("{CELL}/p[1]");
    let changed = file
        .move_to("/body/tbl[2]", Placement::after(first.as_str()).unwrap())
        .unwrap();
    assert!(document_xml(&changed).contains(&format!("</w:tbl>{}</w:customXml>", paragraph("B"))));
    let malformed = table(&table(&paragraph("Existing")));
    let file = open(false, document(&format!("{malformed}{}", paragraph("Old"))));
    let edited = file
        .set("/body/p[1]", props! {Key::wire("text")=>"New"})
        .unwrap();
    assert!(document_xml(&edited).contains(&malformed));
}

#[test]
fn indexed_placement_skips_markers_in_the_flattened_cell() {
    let marks = format!(
        r#"{}<w:bookmarkStart w:id="8" w:name="there"/>{}<w:bookmarkEnd w:id="8"/>{}"#,
        paragraph("A"),
        paragraph("B"),
        paragraph("C")
    );
    for body in [table(&marks), table(&custom(&marks))] {
        let file = open(false, document(&format!("{body}{}", paragraph("Move"))));
        for i in [1, 2] {
            let index = litchi_core::Position::new(i);
            let target = format!("{CELL}/p[{}]", i + 1);
            let added = file
                .add(
                    CELL,
                    NewNode::wire("paragraph")
                        .prop(Key::wire("text"), "New")
                        .at(Placement::Position(index)),
                )
                .unwrap();
            assert_eq!(added.path.to_string(), target);
            assert_eq!(text(&added, &target), "New");
            let moved = file
                .move_to("/body/p[1]", Placement::inside_at(CELL, index).unwrap())
                .unwrap();
            assert_eq!(text(&moved, &target), "Move");
        }
    }
}

#[test]
fn moved_table_keeps_its_inherited_prefix_even_when_the_destination_rebinds_it() {
    let inner = table(&paragraph("Inner")).replace("<w:p>", r#"<w:p x:keep="yes">"#);
    for (wrapper, source) in [
        (custom(&inner), "/body/tbl[1]"),
        (control(&inner), "/body/sdt[1]/tbl[1]"),
    ] {
        let wrapper = wrapper.replacen('>', r#" xmlns:x="urn:source">"#, 1);
        for dest in ["", r#" xmlns:x="urn:other""#] {
            let xml = format!(
                r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"{dest}><w:body>{wrapper}<w:p/></w:body></w:document>"#
            );
            let file = open(false, package(&xml));
            let result = file
                .edit(|tx| tx.move_to(source, Placement::after("/body/p[1]")?))
                .unwrap();
            let after = document_xml(&reopen(result.file(), false));
            assert!(after.contains(r#"<w:tbl xmlns:x="urn:source">"#), "{after}");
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

#[test]
fn a_control_cannot_export_a_paragraph_with_unbound_attributes() {
    let content =
        control(r#"<w:p x:keep="yes"/>"#).replacen("<w:sdt>", r#"<w:sdt xmlns:x="urn:source">"#, 1);
    let file = open(false, document(&format!("{content}<w:p/>")));
    let e = file
        .move_to("/body/sdt[1]/p[1]", Placement::after("/body/p[1]").unwrap())
        .unwrap_err();
    assert_eq!(e.code(), litchi_ops::Code::UnsupportedCapability);
    assert!(e.message().contains("namespace"), "{e}");
}

#[test]
fn emptying_a_final_control_keeps_a_paragraph_in_the_control() {
    let first = paragraph("First");
    let last = paragraph("Last");
    let end = control(&last);
    let plain = table(&format!("{first}{end}"));
    let row = plain
        .replace("<w:tr>", "<w:customXml><w:tr>")
        .replace("</w:tr>", "</w:tr></w:customXml>");
    let marks = r#"<w:bookmarkStart w:id="5" w:name="mark"/><w:bookmarkEnd w:id="5"/>"#;
    let inner = table(&paragraph("Inside"));
    let nested = "sdt[1]/sdt[1]";
    for (body, owner) in [
        (plain, "sdt[1]"),
        (row, "sdt[1]"),
        (table(&custom(&format!("{first}{end}"))), "sdt[1]"),
        (table(&format!("{first}{}", control(&end))), nested),
        (table(&control(&format!("{first}{end}"))), nested),
        (table(&format!("{first}{end}{marks}")), "sdt[1]"),
        (table(&format!("{first}{inner}{first}{end}")), "sdt[1]"),
        (table(&format!("{first}{inner}{end}")), "sdt[1]"),
        (table(&end), "sdt[1]"),
    ] {
        let expected = body.replace(&last, "<w:p/>");
        let target = format!("{CELL}/{owner}/p[1]");
        for eager in [false, true] {
            let file = open(eager, document(&format!("{body}{}", paragraph("Outside"))));
            for change in [
                format!(r#"{{"command":"remove","path":"{target}"}}"#),
                format!(r#"{{"command":"move","path":"{target}","after":"/body/p[1]"}}"#),
            ] {
                let commands = format!("[{change}]");
                let edits = litchi_ops::batch::from_bytes(commands.as_bytes(), &Default::default())
                    .unwrap();
                for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                    let result = file.batch(&edits, mode).unwrap();
                    let saved = reopen(result.file(), eager);
                    let xml = document_xml(&saved);
                    assert!(xml.contains(&expected), "{change} gave {xml}");
                    assert_eq!(xml.contains(&last), change.contains("\"move\""));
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
}

#[test]
fn empty_controls_are_filled_only_when_the_edit_emptied_them() {
    let first = paragraph("First");
    let last = paragraph("Last");
    let end = control(&last);
    let source = format!("{CELL}/sdt[1]/p[1]");
    let file = open(false, document(&table(&format!("{first}{end}"))));
    let moved = file
        .move_to(
            source.as_str(),
            Placement::before(format!("{CELL}/p[1]").as_str()).unwrap(),
        )
        .unwrap();
    assert!(document_xml(&moved).contains(&format!("{last}{first}{}", control("<w:p/>"))));

    let file = open(
        false,
        document(&format!("{}{}", table(&format!("{end}{first}")), end)),
    );
    let removed = file
        .remove(source.as_str())
        .unwrap()
        .remove("/body/sdt[1]/p[1]")
        .unwrap();
    assert_eq!(
        document_xml(&removed),
        document_xml(&file).replace(&last, "<w:p/>")
    );
    // Removing the following paragraph exposes an existing empty control.
    // Leave it intact, even when its content element is self-closing.
    let empty = "<w:sdt><w:sdtPr/><w:sdtContent/></w:sdt>";
    let file = open(false, document(&table(&format!("{first}{empty}{last}"))));
    let removed = file.remove(format!("{CELL}/p[2]").as_str()).unwrap();
    assert_eq!(
        document_xml(&removed),
        document_xml(&file).replace(&last, "<w:p/>")
    );
}

#[test]
fn other_stories_keep_their_only_paragraph() {
    let base = open(false, document(&paragraph("Outside")));
    for (kind, parent) in [
        ("header", "/"),
        ("footer", "/"),
        ("footnote", "/body/p[1]"),
        ("endnote", "/body/p[1]"),
        ("textbox", "/body"),
        ("comment", "/body/p[1]"),
    ] {
        let mut new = NewNode::wire(kind).prop(Key::wire("text"), "Story");
        if kind == "comment" {
            new = new.prop(Key::wire("author"), "Author");
        }
        let added = base.add(parent, new).unwrap();
        let path = format!("{}/p[1]", added.path);
        let file = reopen(&added.file, false);
        if kind != "comment" {
            assert!(file.get(path.as_str()).is_ok(), "{path}");
        }
        assert!(file.remove(path.as_str()).is_err(), "{path}");
        let moved = file.move_to(path.as_str(), Placement::after("/body/p[1]").unwrap());
        if kind == "comment" {
            assert!(moved.is_err(), "{path}");
        } else {
            let moved = reopen(&moved.unwrap(), false);
            assert_eq!(text(&moved, &path), "", "{path}");
            assert_eq!(text(&moved, "/body/p[2]"), "Story", "{path}");
            assert!(moved.remove(path.as_str()).is_err(), "{path}");
        }
        assert_eq!(text(&file, &added.path.to_string()), "Story", "{path}");
    }
}

#[test]
fn an_empty_custom_xml_wrapper_still_occupies_the_control() {
    let last = paragraph("Last");
    let body = table(&format!(
        "{}{}",
        paragraph("First"),
        control(&custom(&last))
    ));
    let file = open(false, document(&body));
    let removed = file.remove(format!("{CELL}/sdt[1]/p[1]").as_str()).unwrap();
    assert_eq!(
        document_xml(&removed),
        document_xml(&file).replace(&last, "")
    );
}

#[test]
fn removing_or_moving_the_whole_inner_control_cannot_empty_the_outer_one() {
    let inner = control(&paragraph("Move"));
    let body = table(&format!("{}{}", paragraph("Keep"), control(&inner)));
    let file = open(false, document(&format!("{body}{}", paragraph("Outside"))));
    let target = format!("{CELL}/sdt[1]/sdt[1]");
    let expected = body.replace(&inner, "<w:p/>");
    let removed = file.remove(target.as_str()).unwrap();
    assert!(document_xml(&removed).contains(&expected));
    let moved = file
        .move_to(target.as_str(), Placement::after("/body/p[1]").unwrap())
        .unwrap();
    assert!(document_xml(&moved).contains(&expected));
    assert!(document_xml(&moved).contains(&inner));
}

#[test]
fn editing_earlier_blocks_leaves_an_existing_table_ending_alone() {
    let first = paragraph("First");
    let inner = table(&paragraph("Inside"));
    let second = paragraph("Second");
    for start in [
        format!("{first}{second}"),
        custom(&format!("{first}{second}")),
        custom(&first),
    ] {
        let file = open(
            false,
            document(&format!(
                "{}{}",
                paragraph("Outside"),
                table(&format!("{start}{inner}"))
            )),
        );
        let target = format!("{CELL}/p[1]");
        let removed = file.remove(target.as_str()).unwrap();
        assert_eq!(
            document_xml(&removed),
            document_xml(&file).replace(&first, "")
        );
        let moved = file
            .move_to(target.as_str(), Placement::after("/body/p[1]").unwrap())
            .unwrap();
        assert!(document_xml(&moved).contains(&format!("{inner}</w:tc>")));
        assert_eq!(text(&moved, "/body/p[2]"), "First");
    }
}

#[test]
fn moving_a_word_element_with_a_wrapper_local_prefix_names_the_namespace() {
    let part = paragraph("Move").replace("w:", "q:");
    for (wrapper, source, dest) in [
        (custom(&part), "/body/p[1]", "/body/p[2]"),
        (control(&part), "/body/sdt[1]/p[1]", "/body/p[1]"),
    ] {
        let wrapper = wrapper.replacen(
            '>',
            r#" xmlns:q="http://schemas.openxmlformats.org/wordprocessingml/2006/main">"#,
            1,
        );
        let file = open(
            false,
            document(&format!("{wrapper}{}", paragraph("Outside"))),
        );
        for suffix in ["", "/r[1]"] {
            let error = file
                .move_to(
                    format!("{source}{suffix}").as_str(),
                    Placement::after(format!("{dest}{suffix}").as_str()).unwrap(),
                )
                .unwrap_err();
            assert_eq!(
                error.code(),
                litchi_ops::Code::UnsupportedCapability,
                "{error}"
            );
            assert!(error.message().contains("namespace"), "{error}");
        }
    }
}

#[test]
fn a_table_placement_at_a_wrapped_paragraph_explains_the_alternative() {
    let file = open(false, document(&table(&custom(&paragraph("First")))));
    let target = format!("{CELL}/p[1]");
    for placement in [
        Placement::Position(litchi_core::Position::new(0)),
        Placement::before(target.as_str()).unwrap(),
        Placement::after(target.as_str()).unwrap(),
    ] {
        let error = file
            .add(
                CELL,
                NewNode::wire("table")
                    .prop(Key::wire("rows"), "1")
                    .prop(Key::wire("cols"), "1")
                    .at(placement),
            )
            .unwrap_err();
        assert_eq!(error.code(), litchi_ops::Code::UnsupportedCapability);
        assert!(
            error.message().contains("custom XML") && error.message().contains("append"),
            "{error}"
        );
    }
}

#[test]
fn a_block_control_keeps_a_paragraph_before_a_multiblock_sibling() {
    let last = paragraph("Last");
    let other = paragraph("Outside");
    let next = control(&format!("{}{}", paragraph("One"), paragraph("Two")));
    let pair = format!("{}{next}", control(&last));
    let plain = table(&format!("{pair}<w:p/>"));
    let wrapped = plain
        .replace("<w:tc>", "<w:sdt><w:sdtContent><w:tc>")
        .replace("</w:tc>", "</w:tc></w:sdtContent></w:sdt>");
    let row = table(&format!("<w:p/>{pair}"))
        .replace("<w:tr>", "<w:customXml><w:tr>")
        .replace("</w:tr>", "</w:tr></w:customXml>");
    let marks = r#"<w:bookmarkStart w:id="8" w:name="keep"/><w:bookmarkEnd w:id="8"/>"#;
    for (body, owner) in [
        (pair.clone(), "/body"),
        (custom(&pair), "/body"),
        (format!("{}{marks}{next}", control(&last)), "/body"),
        (control(&pair), "/body/sdt[1]"),
        (plain, CELL),
        (wrapped, CELL),
        (row, CELL),
    ] {
        let target = format!("{owner}/sdt[1]/p[1]");
        for eager in [false, true] {
            let file = open(eager, document(&format!("{body}{other}")));
            for (kind, extra, expected) in [
                ("remove", "", body.replace(&last, "<w:p/>") + &other),
                (
                    "move",
                    r#","after":"/body/p[1]""#,
                    body.replace(&last, "<w:p/>") + &other + &last,
                ),
                (
                    "swap",
                    r#","path2":"/body/p[1]""#,
                    body.replace(&last, &other) + &last,
                ),
            ] {
                let command = format!(r#"[{{"command":"{kind}","path":"{target}"{extra}}}]"#);
                let edits =
                    litchi_ops::batch::from_bytes(command.as_bytes(), &Default::default()).unwrap();
                for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                    let result = file.batch(&edits, mode).unwrap();
                    let xml = document_xml(&reopen(result.file(), eager));
                    assert!(xml.contains(&expected), "{command} gave {xml}");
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
}

#[test]
fn only_the_emptied_control_gets_a_replacement_at_the_original_slot() {
    let old = "<w:sdt><w:sdtPr/><w:sdtContent/></w:sdt>";
    let start = r#"<w:bookmarkStart w:id="9" w:name="mark"/>"#;
    let end = r#"<w:bookmarkEnd w:id="9"/>"#;
    let content = paragraph("Remove");
    for (block, step) in [
        (content.clone(), "p[1]"),
        (control(&content), "sdt[1]"),
        (table(&content), "tbl[1]"),
    ] {
        let wrapped = control(&format!("{start}{block}{end}"));
        let file = open(false, document(&format!("{old}<w:p/>{wrapped}<w:p/>")));
        let removed = file
            .remove(format!("/body/sdt[2]/{step}").as_str())
            .unwrap();
        assert_eq!(
            document_xml(&removed),
            document_xml(&file).replace(&block, "<w:p/>")
        );
    }
    let keep = paragraph("Keep");
    let file = open(false, document(&control(&format!("{content}{keep}"))));
    let removed = file.remove("/body/sdt[1]/p[1]").unwrap();
    assert_eq!(
        document_xml(&removed),
        document_xml(&file).replace(&content, "")
    );
}

#[test]
fn replacing_text_keeps_an_equation_and_identifies_opaque_values() {
    use litchi_ops::{
        Code,
        batch::{Options, Unsupported},
    };
    const P: &str = "/body/p[1]";
    let math = "<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>";
    let control =
        "<w:sdt><w:sdtPr/><w:sdtContent><w:r><w:t>value</w:t></w:r></w:sdtContent></w:sdt>";
    let field = r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>"#;
    for (object, reason) in [
        (math, None),
        (control, Some("control")),
        (field, Some("field")),
    ] {
        let data = package(&format!(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><w:body><w:p><w:r><w:t>old</w:t></w:r>{object}<w:r><w:t>text</w:t></w:r></w:p><w:sectPr/></w:body></w:document>"#
        ));
        for eager in [false, true] {
            let f = open(eager, data.clone());
            let item=litchi_ops::batch::from_bytes(br#"[{"command":"set","path":"/body/p[1]","props":{"TeXt":"updated","align":"center"}}]"#,&Default::default()).unwrap();
            if let Some(name) = reason {
                let err = f.apply(&item[0]).unwrap_err();
                assert_eq!(err.code(), Code::UnsupportedProperty);
                assert!(err.message().contains(name), "{err}");
                assert_eq!(err.property_wire(), Some("TeXt"));
            }
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let options = Options::new().unsupported(Unsupported::Warn).mode(mode);
                let edit = f.batch_with(&item, &options).unwrap();
                let saved = reopen(edit.file(), eager);
                assert!(document_xml(&saved).contains(object));
                assert!(super::has_format(&saved, P, "align", "center"));
                assert_eq!(
                    text(&saved, P),
                    if reason.is_some() {
                        text(&f, P)
                    } else {
                        "updated".to_owned()
                    }
                );
                assert_eq!(
                    edit.patch()
                        .inverse()
                        .apply(edit.file())
                        .unwrap()
                        .to_bytes()
                        .unwrap(),
                    data
                );
            }
        }
    }
}

#[test]
fn unchanged_words_stay_on_their_side_of_an_equation() {
    let math = "<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>";
    let data = package(&format!(
        r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><w:body><w:p><w:r><w:t>where </w:t></w:r>{math}<w:r><w:t> is é</w:t></w:r></w:p><w:sectPr/></w:body></w:document>"#
    ));
    for (new, before, after) in [
        ("and where  is é", "and where ", " is é"),
        ("where  is not é", "where ", " is not é"),
        ("here  is é", "here ", " is é"),
        ("where  is è", "where ", " is è"),
        ("where so is é", "where so", " is é"),
        (" is é", "", " is é"),
        ("where ", "where ", ""),
        ("something", "something", ""),
    ] {
        for eager in [false, true] {
            let file = open(eager, data.clone());
            let edited = file
                .set("/body/p[1]", props! {Key::wire("text")=>new})
                .unwrap();
            let xml = document_xml(&reopen(&edited, eager));
            let (left, right) = xml.split_once(math).unwrap();
            let plain = |xml: &str| -> String {
                xml.split("<w:t")
                    .skip(1)
                    .filter_map(|part| part.split_once('>')?.1.split_once("</w:t>"))
                    .map(|(text, _)| text)
                    .collect()
            };
            assert_eq!(
                (plain(left), plain(right)),
                (before.into(), after.into()),
                "{new}"
            );
        }
    }
}
