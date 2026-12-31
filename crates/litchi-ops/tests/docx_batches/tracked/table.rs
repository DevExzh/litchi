use super::super::{applied, items};
use super::{open, reject, xml};
use litchi_ops::{BatchMode, Code, Props};

const TABLE: &str = r#"<w:tbl><w:tblGrid><w:gridCol w:w="2400"/><w:gridCol w:w="2400"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc><w:tc><w:tcPr/><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc></w:tr><w:tr><w:trPr><w:cantSplit/></w:trPr><w:tc><w:p><w:r><w:t>C</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>D</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#;

// Word leaves this span and preferred width after deleting the last
// cell of a two-column row. Its second position can be filled again.
fn restorable() -> String {
    TABLE
        .replacen(
            "<w:tc>",
            r#"<w:tc><w:tcPr><w:tcW w:type="dxa" w:w="2400"/><w:gridSpan w:val="2"/></w:tcPr>"#,
            1,
        )
        .replace(
            "<w:tc><w:tcPr/><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc>",
            "",
        )
}

#[test]
fn table_changes_preserve_positions_review_replay_and_exact_undo() {
    let file = open(&restorable());
    let commands = items(
        r#"[
        {"command":"add","parent":"/body/tbl[1]","type":"row","index":1,"props":{"revision.author":"Ada","revision.id":17,"header":true}},
        {"command":"remove","path":"/body/tbl[1]/tr[3]","props":{"revision.type":"del","revision.author":"Ada"}},
        {"command":"add","parent":"/body/tbl[1]/tr[1]","type":"cell","index":1,"props":{"revision.author":"Ada","revision.type":"ins","text":"new"}},
        {"command":"remove","path":"/body/tbl[1]/tr[2]/tc[1]","props":{"revision.author":"Ada"}}
    ]"#,
    );
    let mut single = file.clone();
    for command in &commands {
        single = single.apply(command).unwrap().into_file();
    }
    assert!(xml(&single).contains(r#"<w:trPr><w:cantSplit/><w:del "#));
    assert!(single.get("/revision[@id=17]").is_ok());
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = file.batch(&commands, mode).unwrap();
        for item in result.value() {
            applied(item);
        }
        assert_eq!(xml(result.file()), xml(&single));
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
        let replay = litchi_ops::create(litchi_core::FileFormat::Docx)
            .unwrap()
            .batch(result.file().dump().unwrap().items(), mode)
            .unwrap();
        for edited in [result.file(), replay.file()] {
            assert_eq!(edited.query("revision[@author=Ada]").unwrap().count(), 4);
            assert_eq!(
                reject(edited, "/revision").text().unwrap(),
                file.text().unwrap()
            );
            let accepted = edited
                .set("/revision", Props::from_wire([("action", "accept")]))
                .unwrap();
            assert_eq!(accepted.query("revision").unwrap().count(), 0);
            assert_eq!(accepted.query("tr").unwrap().count(), 2);
            assert_eq!(accepted.query("tc").unwrap().count(), 3);
            assert_eq!(
                accepted
                    .text()
                    .unwrap()
                    .split_whitespace()
                    .collect::<Vec<_>>(),
                ["A", "new"]
            );
        }
    }
}

#[test]
fn a_row_cannot_take_a_range_endpoint_or_another_authors_insertion() {
    for (body, obstacle) in [
        (
            TABLE
                .replacen(
                    "<w:p>",
                    r#"<w:p><w:bookmarkStart w:id="7" w:name="range"/>"#,
                    1,
                )
                .replace(
                    "<w:t>C</w:t></w:r>",
                    r#"<w:t>C</w:t></w:r><w:bookmarkEnd w:id="7"/>"#,
                ),
            "range",
        ),
        (
            TABLE.replacen(
                "<w:tr>",
                r#"<w:tr><w:trPr><w:ins w:id="1" w:author="Ben"/></w:trPr>"#,
                1,
            ),
            "insertion",
        ),
    ] {
        let file = open(&body);
        let error = file.apply(&items(r#"[{"command":"remove","path":"/body/tbl[1]/tr[1]","props":{"Revision.Author":"Ada"}}]"#)[0]).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert_eq!(error.property_wire(), Some("Revision.Author"));
        assert!(error.message().contains(obstacle), "{error}");
    }
}

#[test]
fn cancelling_a_table_insertion_restores_the_grid_and_every_sibling_byte() {
    let source = litchi_ops::open_bytes(
        include_bytes!("../../../../../test-data/ooxml/docx/table-alignment.docx").to_vec(),
    )
    .unwrap();
    let deleted = source.apply(remove("/body/tbl[2]/tr[2]/tc[3]")).unwrap();
    let vacant = review(deleted.file(), "accept");
    for (source, parent, kind, target) in [
        (source, "/body/tbl[1]", "row", "/body/tbl[1]/tr[4]"),
        (
            vacant,
            "/body/tbl[2]/tr[2]",
            "cell",
            "/body/tbl[2]/tr[2]/tc[3]",
        ),
    ] {
        let json = format!(
            r#"[
            {{"command":"add","parent":"{parent}","type":"{kind}","props":{{"revision.author":"Ada"}}}},
            {{"command":"remove","path":"{target}","props":{{"revision.author":"Ada"}}}}
        ]"#
        );
        let commands = items(&json);
        let added = source.apply(&commands[0]).unwrap().into_file();
        assert_eq!(xml(&reject(&added, "/revision")), xml(&source));
        assert_eq!(xml(added.apply(&commands[1]).unwrap().file()), xml(&source));
    }
}

#[test]
fn tracked_table_changes_respect_the_enclosing_control() {
    let file = open(&format!(
        r#"<w:sdt><w:sdtPr><w:lock w:val="contentLocked"/></w:sdtPr><w:sdtContent>{TABLE}</w:sdtContent></w:sdt>"#
    ));
    for command in items(
        r#"[
        {"command":"add","parent":"/body/sdt[1]/tbl[1]","type":"row","props":{"Revision.Author":"Ada"}},
        {"command":"remove","path":"/body/sdt[1]/tbl[1]/tr[1]","props":{"Revision.Author":"Ada"}}
    ]"#,
    ) {
        let error = file.apply(command).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert_eq!(error.property_wire(), Some("Revision.Author"));
        assert!(error.message().contains("control"));
    }
}

#[test]
fn conflicting_tracked_row_and_cell_properties_are_atomic() {
    let file = open(TABLE);
    for (path, kind, first, second) in [
        (
            "/body/tbl[1]",
            "row",
            ("height", "12"),
            ("height.atLeast", "90"),
        ),
        (
            "/body/tbl[1]/tr[1]",
            "cell",
            ("text", "first"),
            ("TEXT", "second"),
        ),
    ] {
        for [a, b] in [[first, second], [second, first]] {
            let node = litchi_ops::NewNode::wire(kind)
                .prop(litchi_ops::Key::wire(a.0), a.1)
                .prop(litchi_ops::Key::wire("revision.author"), "Ada")
                .prop(litchi_ops::Key::wire(b.0), b.1);
            let error = file.add(path, node).unwrap_err();
            assert_eq!(error.code(), Code::InvalidValue);
            assert_eq!(error.property_wire(), Some(b.0));
        }
    }
}

#[test]
fn a_cell_selector_can_cancel_an_insertion_and_delete_a_matching_sibling() {
    let file = open(&restorable());
    let commands = items(
        r#"[
        {"command":"add","parent":"/body/tbl[1]/tr[1]","type":"cell","props":{"text":"D","revision.author":"Ada"}},
        {"command":"remove","path":"/body/tbl[1]/tc[text=D]","props":{"revision.author":"Ada"}}
    ]"#,
    );
    let changed = file.batch(&commands, BatchMode::Atomic).unwrap();
    assert_eq!(changed.file().query("revision").unwrap().count(), 1);
    assert_eq!(
        reject(changed.file(), "/revision").text().unwrap(),
        file.text().unwrap()
    );
    let accepted = changed
        .file()
        .set("/revision", Props::from_wire([("action", "accept")]))
        .unwrap();
    assert_eq!(accepted.query("tc").unwrap().count(), 2);
    assert!(!accepted.text().unwrap().contains('D'));
}

#[test]
fn undo_restores_absent_and_empty_property_sets_exactly() {
    for (element, props, target) in [
        ("tr", "trPr", "/body/tbl[1]/tr[1]"),
        ("tc", "tcPr", "/body/tbl[1]/tr[1]/tc[1]"),
    ] {
        for initial in [
            String::new(),
            format!("<w:{props}/>"),
            format!(r#"<w:{props} xmlns:x="urn:extra"><x:extra x:id="keep"/></w:{props}>"#),
        ] {
            let tag = format!("<w:{element}>");
            let file = open(&TABLE.replacen(&tag, &format!("{tag}{initial}"), 1));
            let request = format!(
                r#"[{{"command":"remove","path":"{target}","props":{{"revision.author":"Ada"}}}}]"#
            );
            let commands = items(&request);
            let changed = file.apply(&commands[0]).unwrap();
            assert_eq!(
                changed
                    .patch()
                    .inverse()
                    .apply(changed.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                file.to_bytes().unwrap()
            );
            let restored = reject(changed.file(), "/revision");
            assert_eq!(restored.text().unwrap(), file.text().unwrap());
            if initial.contains("x:extra") {
                assert_eq!(xml(&restored), xml(&file));
            }
        }
    }
}

fn review(file: &litchi_ops::File, action: &str) -> litchi_ops::File {
    file.set("/revision", Props::from_wire([("action", action)]))
        .unwrap()
}

fn remove(path: &str) -> litchi_ops::BatchItem<'_> {
    let mut cmd = litchi_ops::BatchItem::new("remove");
    cmd.path = Some(path.into());
    cmd.props = Some(Props::from_wire([("revision.author", "Mira")]));
    cmd
}

#[test]
fn review_keeps_rows_and_cells_inside_sibling_wrappers() {
    for (begin, end) in [
        (
            r#"<w:sdt><w:sdtPr><w:id w:val="7"/></w:sdtPr><w:sdtContent>"#,
            "</w:sdtContent></w:sdt>",
        ),
        (r#"<w:customXml w:element="data">"#, "</w:customXml>"),
    ] {
        for (tag, path, keep) in [
            ("tr", "/body/tbl[1]/tr[1]", "C"),
            ("tc", "/body/tbl[1]/tr[1]/tc[1]", "B"),
        ] {
            let (before, tail) = TABLE.split_once(&format!("</w:{tag}>")).unwrap();
            let (other, after) = tail.split_once(&format!("</w:{tag}>")).unwrap();
            let body = format!("{before}</w:{tag}>{begin}{other}</w:{tag}>{end}{after}");
            let file = open(&body);
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let result = file.batch([remove(path)], mode).unwrap();
                applied(&result.value()[0]);
                let accepted = xml(&review(result.file(), "accept"));
                assert!(
                    accepted.contains(begin) && accepted.contains(end),
                    "{accepted}"
                );
                assert!(accepted.contains(&format!(">{keep}<")) && !accepted.contains(">A<"));
                assert_eq!(
                    review(result.file(), "reject").text().unwrap(),
                    file.text().unwrap()
                );
            }
        }
    }
}

#[test]
fn tracked_removal_follows_word_namespaces_across_prefix_changes() {
    for (tag, path, keep) in [
        ("tr", "/body/tbl[1]/tr[1]", "C"),
        ("tc", "/body/tbl[1]/tr[1]/tc[1]", "B"),
    ] {
        let mixed = TABLE
            .replacen(&format!("<w:{tag}>"), &format!("<z:{tag}>"), 1)
            .replacen(&format!("</w:{tag}>"), &format!("</z:{tag}>"), 1)
            .replace(
                "<w:tbl>",
                r#"<w:tbl xmlns:z="http://schemas.openxmlformats.org/wordprocessingml/2006/main">"#,
            );
        for body in [
            mixed.clone(),
            mixed.replacen(
                &format!("<z:{tag}>"),
                &format!(r#"<x:{tag} xmlns:x="urn:extension"/><z:{tag}>"#),
                1,
            ),
        ] {
            let file = open(&body);
            let changed = file.apply(remove(path)).unwrap();
            let accepted = xml(&review(changed.file(), "accept"));
            assert!(
                !accepted.contains(">A<") && accepted.contains(&format!(">{keep}<")),
                "{accepted}"
            );
            assert_eq!(
                review(changed.file(), "reject").text().unwrap(),
                file.text().unwrap()
            );
        }
    }
}

#[test]
fn cancelling_an_inserted_member_preserves_other_authors_live_revisions() {
    let row = TABLE
        .replacen(
            "<w:tr>",
            r#"<w:tr><w:trPr><w:ins w:id="1" w:author="Mira"/></w:trPr>"#,
            1,
        )
        .replacen(
            "<w:tc>",
            r#"<w:tc><w:tcPr><w:cellIns w:id="2" w:author="Rob"/></w:tcPr>"#,
            1,
        );
    let cell = TABLE
        .replacen(
            "<w:tc>",
            r#"<w:tc><w:tcPr><w:cellIns w:id="1" w:author="Mira"/></w:tcPr>"#,
            1,
        )
        .replacen("<w:r>", r#"<w:ins w:id="2" w:author="Rob"><w:r>"#, 1)
        .replacen("</w:r>", "</w:r></w:ins>", 1);
    for (body, path) in [
        (row, "/body/tbl[1]/tr[1]"),
        (cell, "/body/tbl[1]/tr[1]/tc[1]"),
    ] {
        let error = open(&body).apply(remove(path)).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert!(error.message().contains("author"), "{error}");
    }
}

#[test]
fn pending_deletions_cannot_receive_nested_changes() {
    for (tag, props, marker) in [("tr", "trPr", "del"), ("tc", "tcPr", "cellDel")] {
        let body = TABLE.replacen(
            &format!("<w:{tag}>"),
            &format!(r#"<w:{tag}><w:{props}><w:{marker} w:author="Rob" w:id="9"/></w:{props}>"#),
            1,
        );
        let file = open(&body);
        let err = file.apply(remove("/body/tbl[1]/tr[1]/tc[1]")).unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedProperty);
        for command in items(
            r#"[
            {"command":"set","path":"/body/tbl[1]/tr[1]/tc[1]/p[1]/r[1]","props":{"text":"Mine","revision.author":"Mira"}},
            {"command":"set","path":"/body","props":{"find":"A","replace":"Mine","revision.author":"Mira"}}
        ]"#,
        ) {
            let err = file.apply(command).unwrap_err();
            assert_eq!(err.property_wire(), Some("revision.author"));
            assert!(err.message().contains("deletion"), "{err}");
        }
        if tag == "tr" {
            let err = file
                .add(
                    "/body/tbl[1]/tr[1]",
                    litchi_ops::NewNode::wire("cell")
                        .prop(litchi_ops::Key::wire("revision.author"), "Mira"),
                )
                .unwrap_err();
            assert!(err.message().contains("deletion"), "{err}");
        }
    }
}

#[test]
fn a_tracked_row_can_stand_before_a_row_marked_for_deletion() {
    let file = open(TABLE);
    let commands = items(
        r#"[
        {"command":"remove","path":"/body/tbl[1]/tr[1]","props":{"revision.author":"Ada"}},
        {"command":"add","parent":"/body/tbl[1]","type":"row","index":0,"props":{"revision.author":"Ada"}}
    ]"#,
    );
    let deleted = file.apply(&commands[0]).unwrap().into_file();
    let single = deleted.apply(&commands[1]).unwrap().into_file();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = file.batch(&commands, mode).unwrap();
        for item in result.value() {
            applied(item);
        }
        assert_eq!(xml(result.file()), xml(&single));
        let undone = result.patch().inverse().apply(result.file()).unwrap();
        assert_eq!(undone.to_bytes().unwrap(), file.to_bytes().unwrap());
    }
    assert_eq!(
        reject(&single, "/revision").text().unwrap(),
        file.text().unwrap()
    );
    let accepted = review(&single, "accept");
    assert_eq!(accepted.query("tr").unwrap().count(), 2);
    assert_eq!(
        accepted
            .text()
            .unwrap()
            .split_whitespace()
            .collect::<Vec<_>>(),
        ["C", "D"]
    );
    // The deleted row itself stays closed to a second deletion.
    assert!(deleted.apply(&commands[0]).is_err());
}

#[test]
fn accepting_a_cell_deletion_gives_the_vacated_columns_to_the_surviving_neighbor() {
    let file = open(TABLE);
    for n in [1, 2] {
        let changed = file
            .apply(remove(&format!("/body/tbl[1]/tr[1]/tc[{n}]")))
            .unwrap();
        let accepted = xml(&review(changed.file(), "accept"));
        let (first, last) = accepted.split_once("</w:tr>").unwrap();
        assert!(
            first.contains("gridSpan") && first.contains(r#"w:val="2""#),
            "{first}"
        );
        assert!(!last.contains("gridSpan"));
        assert!(!xml(&review(changed.file(), "reject")).contains("gridSpan"));
    }
}
#[test]
fn accepted_row_changes_repair_vertical_merge_boundaries() {
    let body = TABLE
        .replacen(
            "<w:tc>",
            r#"<w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr>"#,
            1,
        )
        .replace(
            "<w:tc><w:p><w:r><w:t>C",
            "<w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p><w:r><w:t>C",
        );
    let file = open(&body);
    for cmd in items(
        r#"[
        {"command":"remove","path":"/body/tbl[1]/tr[1]","props":{"revision.author":"Mira"}},
        {"command":"remove","path":"/body/tbl[1]/tr[2]","props":{"revision.author":"Mira"}},
        {"command":"add","parent":"/body/tbl[1]","type":"row","index":1,"props":{"revision.author":"Mira"}}
    ]"#,
    ) {
        let result = file.apply(cmd).unwrap();
        assert_eq!(
            xml(&review(result.file(), "reject"))
                .matches("vMerge")
                .count(),
            2
        );
        assert!(!xml(&review(result.file(), "accept")).contains("vMerge"));
    }
}
#[test]
fn merged_cells_are_checked_in_their_own_table() {
    for marker in [
        r#"<w:hMerge w:val="restart"/>"#,
        r#"<w:vMerge w:val="restart"/>"#,
    ] {
        let merged = TABLE.replacen("<w:tc>", &format!("<w:tc><w:tcPr>{marker}</w:tcPr>"), 1);
        let file = open(&TABLE.replacen("<w:tc>", &format!("<w:tc>{merged}"), 1));
        let nested = "/body/tbl[1]/tr[1]/tc[1]/tbl[1]/tr[1]";
        let error = file.apply(remove(&format!("{nested}/tc[2]"))).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert!(error.message().contains("merge"), "{error}");
        file.apply(remove("/body/tbl[1]/tr[1]/tc[2]")).unwrap();
    }
}

#[test]
fn tracked_insertions_cannot_expand_the_grid_or_pad_another_row() {
    let file = open(TABLE);
    for cmd in items(
        r#"[
      {"command":"add","parent":"/body/tbl[1]/tr[1]","type":"cell","index":1,"props":{"text":"New","width":"1200","Revision.Author":"Mira"}},
      {"command":"add","parent":"/body/tbl[1]","type":"row","props":{"cols":3,"Revision.Author":"Mira"}}
    ]"#,
    ) {
        let error = file.apply(cmd).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert_eq!(error.property_wire(), Some("Revision.Author"));
        assert!(error.message().contains("grid"), "{error}");
    }
}

#[test]
fn cancelling_the_only_cell_must_not_cancel_another_authors_row() {
    let file = open(
        r#"<w:tbl><w:tr><w:trPr><w:ins w:author="Rob" w:id="1"/></w:trPr><w:tc><w:tcPr><w:cellIns w:author="Mira" w:id="2"/></w:tcPr><w:p/></w:tc></w:tr><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>"#,
    );
    let error = file.apply(remove("/body/tbl[1]/tr[1]/tc[1]")).unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert!(error.message().contains("author"));
}

#[test]
fn removing_a_column_preserves_the_fixed_table_width_on_acceptance() {
    let file = open(
        r#"<w:tbl><w:tblPr><w:tblW w:type="dxa" w:w="6000"/><w:tblLayout w:type="fixed"/></w:tblPr>
        <w:tblGrid><w:gridCol w:w="1400"/><w:gridCol w:w="2400"/><w:gridCol w:w="2200"/></w:tblGrid>
        <w:tr><w:tc><w:tcPr><w:tcW w:type="dxa" w:w="1400"/></w:tcPr><w:p/></w:tc><w:tc><w:tcPr><w:tcW w:type="dxa" w:w="2400"/></w:tcPr><w:p/></w:tc><w:tc><w:tcPr><w:tcW w:type="dxa" w:w="2200"/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>"#,
    );
    for (n, left, right) in [(1, 3130, 2870), (2, 2333, 3667), (3, 2211, 3789)] {
        let edited = file
            .apply(remove(&format!("/body/tbl[1]/tr[1]/tc[{n}]")))
            .unwrap();
        let accepted = xml(&review(edited.file(), "accept"));
        assert!(
            accepted.contains(&format!(
                r#"<w:gridCol w:w="{left}"/><w:gridCol w:w="{right}"/>"#
            )),
            "{accepted}"
        );
        assert_eq!(xml(&review(edited.file(), "reject")), xml(&file));
    }
}

#[test]
fn nonmatching_deletions_across_every_row_need_a_grid_decision() {
    let file = open(TABLE);
    let first = file.apply(remove("/body/tbl[1]/tr[1]/tc[1]")).unwrap();
    let error = first
        .file()
        .apply(remove("/body/tbl[1]/tr[2]/tc[2]"))
        .unwrap_err();
    assert_eq!(error.property_wire(), Some("revision.author"));
    assert!(error.message().contains("grid"));
    let aligned = first
        .file()
        .apply(remove("/body/tbl[1]/tr[2]/tc[1]"))
        .unwrap();
    let accepted = review(aligned.file(), "accept");
    assert_eq!(accepted.query("tc").unwrap().count(), 2);
    assert_eq!(xml(&accepted).matches("<w:gridCol ").count(), 1);
}

#[test]
fn settling_text_box_copies_rebases_cell_and_row_deletions() {
    let story = |id: usize| {
        format!(
            r#"<w:p><w:del w:id="{id}" w:author="Ben"><w:r><w:delText>Old</w:delText></w:r></w:del><w:ins w:id="{}" w:author="Ben"><w:r><w:t>New words</w:t></w:r></w:ins></w:p>"#,
            id + 1
        )
    };
    let drawing = format!(
        r#"<w:p><w:r><m:AlternateContent xmlns:m="http://schemas.openxmlformats.org/markup-compatibility/2006">
        <m:Choice xmlns:s="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" Requires="s"><w:drawing><s:wsp><s:txbx><w:txbxContent>{}</w:txbxContent></s:txbx></s:wsp></w:drawing></m:Choice>
        <m:Fallback><w:pict xmlns:v="urn:schemas-microsoft-com:vml"><v:shape id="Box"><v:textbox><w:txbxContent>{}</w:txbxContent></v:textbox></v:shape></w:pict></m:Fallback>
        </m:AlternateContent></w:r></w:p>"#,
        story(7),
        story(17)
    );
    let file = open(&TABLE.replacen("<w:tc>", &format!("<w:tc>{drawing}"), 1));
    for (path, gone) in [
        ("/body/tbl[1]/tr[1]/tc[1]", "A"),
        ("/body/tbl[1]/tr[1]/tc[2]", "B"),
        ("/body/tbl[1]/tr[2]", "C"),
    ] {
        let pending = file.apply(remove(path)).unwrap().into_file();
        let boxed = pending.set(
            "/body/textbox[1]/p[1]",
            Props::from_wire([("align", "right"), ("ReVision.Author", "Tia")]),
        );
        if gone == "A" {
            let error = boxed.unwrap_err();
            assert_eq!(error.property_wire(), Some("ReVision.Author"));
            assert!(error.message().contains("deletion"));
        } else {
            assert_eq!(xml(&boxed.unwrap()).matches("w:pPrChange ").count(), 2);
        }
        for (action, word) in [("accept", "New words"), ("reject", "Old")] {
            let settled = review(&pending, action);
            assert_eq!(settled.query("revision").unwrap().count(), 0);
            let raw = xml(&settled);
            let keep = action == "reject" || gone != "A";
            assert_eq!(
                raw.matches(&format!(">{word}<")).count(),
                if keep { 2 } else { 0 }
            );
            assert_eq!(raw.contains(&format!(">{gone}<")), action == "reject");
            assert_eq!(raw.contains("gridSpan"), action == "accept" && gone != "C");
            assert!(raw.contains(if gone == "A" { ">B<" } else { ">A<" }));
        }
    }
}

#[test]
fn promoting_a_merge_continuation_preserves_extension_bindings() {
    for continuation in [
        r#"<w:vMerge xmlns:merge="urn:extension" merge:val="keep"/>"#,
        r#"<vMerge xmlns="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:merge="urn:extension" merge:val="keep"/>"#,
    ] {
        let mut body = String::from("<w:tbl>");
        for marker in [
            r#"<w:vMerge w:val="restart"/>"#,
            continuation,
            "<w:vMerge/>",
        ] {
            body.push_str(&format!(
                "<w:tr><w:tc><w:tcPr>{marker}</w:tcPr><w:p/></w:tc></w:tr>"
            ));
        }
        body.push_str("</w:tbl>");
        let file = open(&body);
        let deleted = file.apply(remove("/body/tbl[1]/tr[1]")).unwrap();
        let accepted = xml(&review(deleted.file(), "accept"));
        assert_eq!(accepted.matches("xmlns:merge=").count(), 1);
        assert!(accepted.contains(r#"merge:val="keep""#));
        assert!(accepted.contains(r#":val="restart""#));
    }
}

#[test]
fn replay_preserves_column_spans_in_a_table_beside_pending_revisions() {
    let file = open(&format!(
        r#"<w:p><w:ins w:id="1" w:author="Sam"><w:r><w:t>before</w:t></w:r></w:ins></w:p>{}<w:p/>"#,
        restorable()
    ));
    let dump = file.dump().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = litchi_ops::create(litchi_core::FileFormat::Docx)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        for item in replay.value() {
            applied(item);
        }
        let result = xml(replay.file());
        assert!(result.contains(r#"<w:gridSpan w:val="2"/>"#));
        assert!(result.contains(r#"w:author="Sam""#));
    }
}
