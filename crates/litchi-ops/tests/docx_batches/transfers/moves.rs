//! Moving a block takes its resources and leaves the other stories intact.
use super::{BatchMode, check, content, items, open, parts};

fn setup() -> litchi_ops::File {
    open(false).batch(items(r#"[
        {"command":"add","parent":"/body","type":"table","props":{"rows":1,"cols":1,"data":"inside"}},
        {"command":"add","parent":"/","type":"header","props":{"text":"header"}},
        {"command":"add","parent":"/","type":"footer","props":{"text":"footer"}},
        {"command":"add","parent":"/body/p[2]","type":"footnote","props":{"text":"note"}},
        {"command":"add","parent":"/body/p[2]","type":"endnote","props":{"text":"end"}},
        {"command":"add","parent":"/body","type":"textbox","props":{"text":"box"}}
    ]"#), BatchMode::Atomic).unwrap().into_file()
}

#[test]
fn blocks_cross_stories_with_exact_undo_and_redo() {
    let file = setup();
    for dest in [
        "/header[1]",
        "/footer[1]",
        "/footnote[1]",
        "/endnote[1]",
        "/body/textbox[1]",
    ] {
        let moved = check(
            &file,
            &format!(
                r#"[
          {{"command":"move","path":"/body/p[1]","to":"{dest}","props":{{"align":"center"}}}},
          {{"command":"move","path":"/body/tbl[1]","before":"{dest}/p[2]"}}
        ]"#
            ),
        );
        assert_eq!(
            content(&moved, &format!("{dest}/p[2]")),
            "FIRST_PRIVATEtail"
        );
        assert_eq!(
            content(&moved, &format!("{dest}/tbl[1]/tr[1]/tc[1]/p[1]")),
            "inside"
        );
        assert_eq!(content(&moved, "/body/p[1]"), "second");
        let back = check(
            &moved,
            &format!(
                r#"[
          {{"command":"move","path":"{dest}/tbl[1]","to":"/body"}},
          {{"command":"move","path":"{dest}/p[2]","to":"/body/tbl[1]/tr[1]/tc[1]","index":0}}
        ]"#
            ),
        );
        assert_eq!(
            content(&back, "/body/tbl[1]/tr[1]/tc[1]/p[1]"),
            "FIRST_PRIVATEtail"
        );
    }
}

#[test]
fn only_the_last_use_releases_a_picture_and_a_link() {
    let file = litchi_ops::open_bytes(
        include_bytes!("../../../../../test-data/microsoft-office/word/word-visual-objects.docx")
            .as_slice(),
    )
    .unwrap();
    let file = file.batch(items(r#"[
        {"command":"add","parent":"/","type":"header","props":{"text":"title"}},
        {"command":"add","parent":"/body/p[3]","type":"hyperlink","props":{"text":"site","url":"https://example.org/target"}},
        {"command":"add","parent":"/body","from":"/body/p[3]"}
    ]"#), BatchMode::Atomic).unwrap().into_file();
    let moved = check(
        &file,
        r#"[{"command":"move","path":"/body/p[3]","to":"/header[1]"}]"#,
    );
    let a = parts(&moved);
    let links = |a: &[u8]| {
        String::from_utf8(a.to_vec())
            .unwrap()
            .matches("example.org/target")
            .count()
    };
    assert_eq!(links(&a["word/_rels/document.xml.rels"]), 1);
    assert_eq!(links(&a["word/_rels/header1.xml.rels"]), 1);
    let back = check(
        &moved,
        r#"[{"command":"move","path":"/header[1]/p[2]","to":"/body"}]"#,
    );
    if let Some(rels) = parts(&back).get("word/_rels/header1.xml.rels") {
        let xml = std::str::from_utf8(rels).unwrap();
        assert!(!xml.contains("<Relationship "), "{xml}");
    }
    assert_eq!(back.query("hyperlink[url~=target]").unwrap().count(), 2);
}

#[test]
fn whole_bookmarks_travel_and_partial_bookmarks_stay_at_the_cut() {
    use super::super::{XML, bytes_with_xml, main_document_xml};
    let xml = XML
        .replace(
            "<w:body>",
            r#"<w:body><w:bookmarkStart w:name="whole" w:id="7"/>"#,
        )
        .replace("<!--between-->", r#"<w:bookmarkEnd w:id="7"/>"#)
        .replace(
            "FIRST_PRIVATE</w:t></w:r>",
            r#"FIRST_PRIVATE</w:t></w:r><w:bookmarkStart w:id="8" w:name="partial"/>"#,
        )
        .replace("<w:sectPr/>", r#"<w:bookmarkEnd w:id="8"/><w:sectPr/>"#);
    let file = litchi_ops::open_bytes(bytes_with_xml(&xml)).unwrap();
    let moved = check(
        &file,
        r#"[
        {"command":"add","parent":"/","type":"header","props":{"text":"title"}},
        {"command":"move","path":"/body/p[1]","to":"/header[1]"}
    ]"#,
    );
    let header = &parts(&moved)["word/header1.xml"];
    let header = std::str::from_utf8(header).unwrap();
    assert!(header.contains("whole") && header.contains("bookmarkEnd"));
    assert!(!header.contains("partial"));
    let body = main_document_xml(&moved);
    assert!(!body.contains("whole"));
    assert!(body.contains("partial") && body.contains("bookmarkEnd"));
}

#[test]
fn cutting_note_text_leaves_its_number_and_a_reusable_paragraph() {
    let file = setup();
    let moved = check(
        &file,
        r#"[
        {"command":"move","path":"/footnote[1]/p[1]","to":"/header[1]"},
        {"command":"move","path":"/endnote[1]/p[1]","to":"/footer[1]"}
    ]"#,
    );
    let archive = parts(&moved);
    for (label, dest, text) in [("footnote", "header", "note"), ("endnote", "footer", "end")] {
        let marker = format!("{label}Ref");
        assert!(
            std::str::from_utf8(&archive[&format!("word/{label}s.xml")])
                .unwrap()
                .contains(&marker)
        );
        assert!(
            !std::str::from_utf8(&archive[&format!("word/{dest}1.xml")])
                .unwrap()
                .contains(&marker)
        );
        assert_eq!(content(&moved, &format!("/{dest}[1]/p[2]")), text);
    }
}

#[test]
fn a_block_control_travels_intact_but_tracking_refuses_the_move() {
    let source = setup().batch(items(r#"[{"command":"add","parent":"/body","type":"sdt","props":{"type":"richText","text":"control","tag":"tag"}}]"#), BatchMode::Atomic).unwrap().into_file();
    let cmd = r#"[{"command":"move","path":"/body/sdt[1]","to":"/footer[1]"}]"#;
    let moved = check(&source, cmd);
    assert_eq!(content(&moved, "/footer[1]/sdt[1]/p[1]"), "control");
    assert_eq!(
        super::layout_value(&moved, "/footer[1]/sdt[1]", "tag").as_deref(),
        Some("tag")
    );
    let tracked = source
        .batch(
            items(r#"[{"command":"set","path":"/","props":{"trackChanges":true}}]"#),
            BatchMode::Atomic,
        )
        .unwrap()
        .into_file();
    let e = tracked.apply(&items(cmd)[0]).unwrap_err();
    assert!(e.message().contains("Track Changes"), "{e}");
}

#[test]
fn swap_exchanges_relationships_and_keeps_the_two_slots() {
    let file = setup();
    let swapped = check(
        &file,
        r#"[
        {"command":"add","parent":"/body/p[1]","type":"hyperlink","props":{"text":"a","url":"https://example.org/first"}},
        {"command":"add","parent":"/body/tbl[1]/tr[1]/tc[1]/p[1]","type":"hyperlink","props":{"text":"b","url":"https://example.org/second"}},
        {"command":"move","path":"/body/p[1]","to":"/footer[1]"},
        {"command":"move","path":"/body/tbl[1]/tr[1]/tc[1]/p[1]","to":"/header[1]"},
        {"command":"swap","path":"/footer[1]/p[2]","path2":"/header[1]/p[2]"},
        {"command":"swap","path":"/body/textbox[1]/p[1]","path2":"/footer[1]/p[2]"}
    ]"#,
    );
    assert_eq!(content(&swapped, "/footer[1]/p[2]"), "box");
    for (path, site) in [
        ("/header[1]/p[2]/hyperlink[1]", "first"),
        ("/body/textbox[1]/p[1]/hyperlink[1]", "second"),
    ] {
        assert_eq!(
            super::layout_value(&swapped, path, "url"),
            Some(format!("https://example.org/{site}"))
        );
    }
}

#[test]
fn exchanging_a_table_and_a_numbered_paragraph_keeps_each_story_valid() {
    let file = setup();
    let swapped = check(
        &file,
        r#"[
        {"command":"swap","path":"/body/p[1]","path2":"/footnote[1]/p[1]"},
        {"command":"swap","path":"/body/tbl[1]","path2":"/header[1]/p[1]"}
    ]"#,
    );
    assert_eq!(content(&swapped, "/footnote[1]/p[1]"), "FIRST_PRIVATEtail");
    assert_eq!(content(&swapped, "/body/p[1]"), "note");
    assert_eq!(
        content(&swapped, "/header[1]/tbl[1]/tr[1]/tc[1]/p[1]"),
        "inside"
    );
    assert!(
        std::str::from_utf8(&parts(&swapped)["word/footnotes.xml"])
            .unwrap()
            .contains("footnoteRef")
    );
}

#[test]
fn a_table_swapped_into_the_last_control_of_a_cell_keeps_a_paragraph_after_it() {
    let file = setup().batch(items(r#"[
        {"command":"add","parent":"/body/tbl[1]/tr[1]/tc[1]","type":"sdt","props":{"type":"richText","text":"last"}},
        {"command":"add","parent":"/header[1]","from":"/body/tbl[1]"}
    ]"#), BatchMode::Atomic).unwrap().into_file();
    let swapped = check(
        &file,
        r#"[{"command":"swap","path":"/body/tbl[1]/tr[1]/tc[1]/sdt[1]/p[1]","path2":"/header[1]/tbl[1]"}]"#,
    );
    assert_eq!(content(&swapped, "/header[1]/p[2]"), "last");
    assert_eq!(
        content(&swapped, "/body/tbl[1]/tr[1]/tc[1]/sdt[1]/p[1]"),
        ""
    );
}

#[test]
fn fallback_hyperlinks_may_use_another_id_only_for_the_same_target() {
    use std::io::{Cursor, Write as _};
    let file = litchi_ops::open_bytes(
        include_bytes!("../../../../../test-data/microsoft-office/word/word-visual-objects.docx")
            .as_slice(),
    )
    .unwrap();
    let file = file.batch(items(r#"[
        {"command":"add","parent":"/body/p[3]","type":"hyperlink","props":{"url":"https://example.org/site","text":"site"}},
        {"command":"add","parent":"/body/textbox[1]","from":"/body/p[3]"}
    ]"#), BatchMode::Atomic).unwrap().into_file();
    let mut archive = parts(&file);
    let xml = std::str::from_utf8(&archive["word/document.xml"]).unwrap();
    let ids = xml
        .split("<w:hyperlink ")
        .skip(1)
        .map(|s| {
            s.split("r:id=\"")
                .nth(1)
                .unwrap()
                .split('"')
                .next()
                .unwrap()
        })
        .collect::<Vec<_>>();
    assert_eq!(ids.len(), 3);
    assert_eq!(ids[1], ids[2]);
    let mut xml = xml.to_owned();
    let at = xml.rfind(ids[2]).unwrap();
    xml.replace_range(at..at + ids[2].len(), ids[0]);
    archive.insert("word/document.xml".to_owned(), xml.into_bytes());
    let cmd = r#"[{"command":"move","path":"/body/textbox[1]/p[3]","to":"/body"}]"#;
    for target in ["site", "other"] {
        let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
        for (name, data) in &archive {
            zip.start_file(name.as_str(), zip::write::SimpleFileOptions::default())
                .unwrap();
            if name == "word/_rels/document.xml.rels" {
                zip.write_all(
                    std::str::from_utf8(data)
                        .unwrap()
                        .replacen("example.org/site", &format!("example.org/{target}"), 1)
                        .as_bytes(),
                )
                .unwrap();
            } else {
                zip.write_all(data).unwrap();
            }
        }
        let input = litchi_ops::open_bytes(zip.finish().unwrap().into_inner()).unwrap();
        if target == "site" {
            let moved = check(&input, cmd);
            assert_eq!(moved.query("hyperlink[url~=site]").unwrap().count(), 2);
        } else {
            assert_eq!(
                input.apply(&items(cmd)[0]).unwrap_err().code(),
                super::Code::UnsupportedCapability
            );
        }
    }
}

#[test]
fn a_control_lock_protects_the_wrapper_and_a_content_lock_protects_its_children() {
    let file=setup().batch(items(r#"[{"command":"add","parent":"/body","type":"sdt","props":{"type":"richText","text":"sample","lock":"sdtLocked"}}]"#), BatchMode::Atomic).unwrap().into_file();
    let outer = items(r#"[{"command":"move","path":"/body/sdt[1]","to":"/header[1]"}]"#);
    assert_eq!(
        file.apply(&outer[0]).unwrap_err().code(),
        super::Code::UnsupportedCapability
    );
    let insert = r#"[{"command":"move","path":"/header[1]/p[1]","to":"/body/sdt[1]"}]"#;
    let edited = check(&file, insert);
    assert_eq!(content(&edited, "/body/sdt[1]/p[2]"), "header");
    let locked = file
        .batch(
            items(r#"[{"command":"set","path":"/body/sdt[1]","props":{"lock":"contentLocked"}}]"#),
            BatchMode::Atomic,
        )
        .unwrap()
        .into_file();
    assert_eq!(
        locked.apply(&items(insert)[0]).unwrap_err().code(),
        super::Code::UnsupportedCapability
    );
}

#[test]
fn a_moved_range_takes_a_number_that_is_free_in_the_other_part() {
    let xml = super::super::main_document_xml(&open(false)).replace(
        "<w:body>",
        r#"<w:body><w:bookmarkStart w:id="0" w:name="Outer"/><w:p><w:r><w:t>outer</w:t></w:r></w:p><w:p><w:r><w:t>end</w:t></w:r></w:p><w:bookmarkEnd w:id="0"/>"#,
    );
    let file = litchi_ops::open_bytes(super::super::bytes_with_xml(&xml)).unwrap();
    let file = file
        .batch(
            items(
                r#"[
        {"command":"add","parent":"/","type":"header","props":{"text":"head"}},
        {"command":"add","parent":"/header[1]","type":"paragraph","props":{"text":"title"}},
        {"command":"add","parent":"/header[1]/p[2]","type":"bookmark","props":{"name":"Inner"}}
    ]"#,
            ),
            BatchMode::Atomic,
        )
        .unwrap()
        .into_file();
    let header = String::from_utf8(parts(&file)["word/header1.xml"].to_vec()).unwrap();
    assert!(header.contains(r#"w:id="0""#), "{header}");
    let moved = check(
        &file,
        r#"[{"command":"move","path":"/header[1]/p[2]","after":"/body/p[1]"}]"#,
    );
    let xml = super::super::main_document_xml(&moved);
    assert_eq!(xml.matches(r#"w:id="0""#).count(), 2, "{xml}");
    let start = xml.find("w:name=\"Inner\"").unwrap();
    let tag = &xml[xml[..start].rfind('<').unwrap()..];
    let id = tag
        .split("w:id=\"")
        .nth(1)
        .unwrap()
        .split('"')
        .next()
        .unwrap();
    assert_ne!(id, "0");
    assert_eq!(
        xml.matches(&format!(r#"<w:bookmarkEnd w:id="{id}""#))
            .count(),
        1,
        "{xml}"
    );
}

#[test]
fn a_swapped_permission_range_uses_its_own_number_and_preserves_extension_attributes() {
    use std::io::{Cursor, Write as _};
    let file = setup();
    let mut archive = parts(&file);
    for (name, outer) in [("word/document.xml", true), ("word/header1.xml", false)] {
        let content = archive.get_mut(name).unwrap();
        let xml = std::str::from_utf8(content).unwrap();
        let xml = if outer {
            xml.replacen(
                "<w:body>",
                r#"<w:body><w:permStart w:id="07" w:edGrp="everyone"/>"#,
                1,
            )
            .replacen("<w:sectPr", r#"<w:permEnd w:id="07"/><w:sectPr"#, 1)
        } else {
            xml.replacen("<w:p>", r#"<w:p xmlns:x="urn:extension"><w:permStart w:id="7" w:edGrp="everyone" x:id="7"/><x:bookmarkStart w:id="7"/>"#, 1)
               .replacen("</w:p>", r#"<w:permEnd w:id="7"/></w:p>"#,1)
        };
        *content = xml.into_bytes();
    }
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (name, data) in archive {
        zip.start_file(name.as_str(), zip::write::SimpleFileOptions::default())
            .unwrap();
        zip.write_all(&data).unwrap();
    }
    let input = litchi_ops::open_bytes(zip.finish().unwrap().into_inner()).unwrap();
    let swapped = check(
        &input,
        r#"[{"command":"swap","path":"/header[1]/p[1]","path2":"/body/p[1]"}]"#,
    );
    let xml = super::super::main_document_xml(&swapped);
    assert!(xml.contains(r#"x:id="7""#), "{xml}");
    assert!(xml.contains(r#"<x:bookmarkStart w:id="7"/>"#));
    assert_eq!(xml.matches(r#"w:id="07""#).count(), 2);
    let id = xml
        .split(r#"<w:permStart w:id=""#)
        .nth(2)
        .unwrap()
        .split('"')
        .next()
        .unwrap();
    assert_ne!(id, "7");
    assert!(xml.contains(&format!(r#"<w:permEnd w:id="{id}""#)));
}

#[test]
fn a_text_box_and_the_body_can_share_a_part_and_a_bookmark_number() {
    use super::super::{bytes_with_xml, main_document_xml};
    let boxed = open(false)
        .batch(
            items(
                r#"[
                    {"command":"add","parent":"/body","type":"textbox","props":{"text":"box"}},
                    {"command":"add","parent":"/body","type":"textbox","props":{"text":"target"}}
                ]"#,
            ),
            BatchMode::Atomic,
        )
        .unwrap()
        .into_file();
    let xml = main_document_xml(&boxed)
        .replace(
            "<w:body>",
            r#"<w:body><w:bookmarkStart w:id="6" w:name="Outer"/>"#,
        )
        .replace(
            "second</w:t></w:r>",
            r#"second</w:t></w:r><w:bookmarkEnd w:id="6"/>"#,
        )
        .replacen(
            "<w:txbxContent><w:p>",
            r#"<w:txbxContent><w:p><w:bookmarkStart w:id="6" w:name="Inner"/>"#,
            1,
        )
        .replacen(
            "</w:p></w:txbxContent>",
            r#"<w:bookmarkEnd w:id="6"/></w:p></w:txbxContent>"#,
            1,
        );
    assert!(xml.contains("Inner"));
    let file = litchi_ops::open_bytes(bytes_with_xml(&xml)).unwrap();
    for (placement, path) in [
        (r#""after":"/body/p[1]""#, "/body/p[2]"),
        (r#""to":"/body/textbox[2]""#, "/body/textbox[2]/p[2]"),
    ] {
        let moved = check(
            &file,
            &format!(r#"[{{"command":"move","path":"/body/textbox[1]/p[1]",{placement}}}]"#),
        );
        let xml = main_document_xml(&moved);
        assert_eq!(xml.matches(r#"w:id="6""#).count(), 2, "{xml}");
        assert!(xml.contains("Inner"));
        assert_eq!(content(&moved, path), "box");
    }
}

#[test]
fn transfers_explain_restricted_drawings_and_note_references() {
    let file = setup();
    for (src, dest, obstacle) in [
        ("/body/p[2]", "/header[1]", "footnote"),
        ("/body/p[3]", "/footnote[1]", "floating drawing"),
    ] {
        for cmd in [
            format!(r#"[{{"command":"move","path":"{src}","to":"{dest}"}}]"#),
            format!(r#"[{{"command":"swap","path":"{src}","path2":"{dest}/p[1]"}}]"#),
        ] {
            let error = file.apply(&items(&cmd)[0]).unwrap_err();
            assert_eq!(error.code(), super::Code::UnsupportedCapability);
            assert!(
                error.message().contains(obstacle) && !error.message().contains("copy"),
                "{error}"
            );
        }
    }
}

#[test]
fn swapping_an_empty_cell_paragraph_explains_where_to_put_the_note_number() {
    let file=setup().batch(items(r#"[{"command":"add","parent":"/body","type":"table","props":{"rows":1,"cols":1}}]"#),BatchMode::Atomic).unwrap().into_file();
    let cell = "/body/tbl[2]/tr[1]/tc[1]/p[1]";
    for note in ["/footnote[1]/p[1]", "/endnote[1]/p[1]"] {
        for (a, b) in [(cell, note), (note, cell)] {
            let error = file.swap(a, b).unwrap_err();
            assert_eq!(error.code(), super::Code::UnsupportedCapability);
            assert!(
                error.message().contains("note number") && error.message().contains("text"),
                "{error}"
            );
        }
    }
}

#[test]
fn review_tracked_transfers_in_both_directions() {
    use litchi_ops::Props;
    let file = setup()
        .batch(
            items(r#"[{"command":"set","path":"/","props":{"trackChanges":true}}]"#),
            BatchMode::Atomic,
        )
        .unwrap()
        .into_file();
    for (target, prior) in [
        ("/header[1]", "header"),
        ("/footer[1]", "footer"),
        ("/footnote[1]", "note"),
        ("/endnote[1]", "end"),
        ("/body/textbox[1]", "box"),
    ] {
        for exchange in [false, true] {
            let command = if exchange {
                format!(r#"[{{"command":"swap","path":"/body/p[1]","path2":"{target}/p[1]"}}]"#)
            } else {
                format!(r#"[{{"command":"move","path":"/body/p[1]","to":"{target}"}}]"#)
            };
            let pending = check(&file, &command);
            let accepted = pending
                .set("/revision", Props::from_wire([("action", "accept")]))
                .unwrap();
            let rejected = pending
                .set("/revision", Props::from_wire([("action", "reject")]))
                .unwrap();
            assert_eq!(content(&rejected, "/body/p[1]"), "FIRST_PRIVATEtail");
            assert_eq!(content(&rejected, &format!("{target}/p[1]")), prior);
            assert!(rejected.get(format!("{target}/p[2]").as_str()).is_err());
            assert_eq!(
                content(&accepted, "/body/p[1]"),
                if exchange { prior } else { "second" }
            );
            assert_eq!(
                content(
                    &accepted,
                    &format!("{target}/p[{}]", if exchange { 1 } else { 2 })
                ),
                "FIRST_PRIVATEtail"
            );
            for reviewed in [accepted, rejected] {
                assert_eq!(reviewed.query("revision").unwrap().count(), 0);
                assert_eq!(
                    std::str::from_utf8(&parts(&reviewed)["word/footnotes.xml"])
                        .unwrap()
                        .matches("footnoteRef/")
                        .count(),
                    1
                );
            }
        }
    }
}

#[test]
fn review_whole_table_transfers_without_reviewing_nested_rows_twice() {
    use litchi_ops::Props;
    let file = setup()
        .batch(
            items(
                r#"[
        {"command":"add","parent":"/body","type":"table","props":{"rows":2,"cols":1,"data":"A;B"}},
        {"command":"move","path":"/body/tbl[2]","to":"/header[1]"},
        {"command":"set","path":"/","props":{"trackChanges":true}}
    ]"#,
            ),
            BatchMode::Atomic,
        )
        .unwrap()
        .into_file();
    for command in [
        r#"[{"command":"swap","path":"/body/tbl[1]","path2":"/header[1]/tbl[1]"}]"#,
        r#"[{"command":"move","path":"/body/tbl[1]","to":"/footer[1]"}]"#,
    ] {
        let moved = check(&file, command);
        for action in ["accept", "reject"] {
            let result = moved
                .set("/revision", Props::from_wire([("action", action)]))
                .unwrap();
            let dest = if action == "reject" {
                "/body"
            } else if command.contains("swap") {
                "/header[1]"
            } else {
                "/footer[1]"
            };
            assert_eq!(
                content(&result, &format!("{dest}/tbl[1]/tr[1]/tc[1]/p[1]")),
                "inside"
            );
            assert_eq!(result.query("revision").unwrap().count(), 0);
            let other = if action == "accept" && command.contains("swap") {
                "/body"
            } else {
                "/header[1]"
            };
            assert_eq!(
                content(&result, &format!("{other}/tbl[1]/tr[2]/tc[1]/p[1]")),
                "B"
            );
        }
    }
}

#[test]
fn a_tracked_nested_table_moves_with_its_rows() {
    let file = setup().batch(items(r#"[
        {"command":"add","parent":"/body","type":"table","props":{"rows":1,"cols":1,"data":"child"}},
        {"command":"move","path":"/body/tbl[2]","before":"/body/tbl[1]/tr[1]/tc[1]/p[1]"},
        {"command":"set","path":"/","props":{"trackChanges":true}}
    ]"#), BatchMode::Atomic).unwrap().into_file();
    let pending = check(
        &file,
        r#"[{"command":"move","path":"/body/tbl[1]/tr[1]/tc[1]/tbl[1]","to":"/footer[1]"}]"#,
    );
    for (action, path) in [
        ("accept", "/footer[1]"),
        ("reject", "/body/tbl[1]/tr[1]/tc[1]"),
    ] {
        let reviewed = pending
            .set(
                "/revision",
                litchi_ops::Props::from_wire([("action", action)]),
            )
            .unwrap();
        assert_eq!(
            content(&reviewed, &format!("{path}/tbl[1]/tr[1]/tc[1]/p[1]")),
            "child"
        );
        assert_eq!(
            content(&reviewed, "/body/tbl[1]/tr[1]/tc[1]/p[1]"),
            "inside"
        );
    }
}

#[test]
fn reviewing_a_tracked_transfer_keeps_neighbouring_tables_apart() {
    let file = setup()
        .batch(
            items(
                r#"[
        {"command":"add","parent":"/body","type":"p","props":{"text":"between"}},
        {"command":"add","parent":"/body","type":"table","props":{"rows":1,"cols":1,"data":"last"}},
        {"command":"add","parent":"/body","type":"table","props":{"rows":1,"cols":1,"data":"top"}},
        {"command":"add","parent":"/header[1]","type":"p","props":{"text":"end"}},
        {"command":"move","path":"/body/tbl[3]","to":"/header[1]","index":1},
        {"command":"set","path":"/","props":{"trackChanges":true}}
    ]"#,
            ),
            BatchMode::Atomic,
        )
        .unwrap()
        .into_file();
    let kinds = |file: &litchi_ops::File, part: &str| {
        let xml = String::from_utf8(parts(file).remove(part).unwrap()).unwrap();
        let (mut depth, mut kinds) = (0, String::new());
        for tag in xml.split('<') {
            if tag.starts_with("w:tbl>") || tag.starts_with("w:tbl ") {
                depth += 1;
                kinds.push('t');
            } else if tag.starts_with("/w:tbl>") {
                depth -= 1;
            } else if depth == 0
                && (tag.starts_with("w:p>") || tag.starts_with("w:p ") || tag.starts_with("w:p/"))
            {
                kinds.push('p');
            }
        }
        kinds
    };
    let paragraph = file
        .query("p:contains(between)")
        .unwrap()
        .next()
        .unwrap()
        .unwrap()
        .path()
        .to_string();
    for (command, part) in [
        (
            r#"[{"command":"move","path":"/body/tbl[1]","before":"/header[1]/tbl[1]"}]"#.to_owned(),
            "word/header1.xml",
        ),
        (
            r#"[{"command":"move","path":"/body/tbl[1]","after":"/header[1]/tbl[1]"}]"#.to_owned(),
            "word/header1.xml",
        ),
        (
            format!(r#"[{{"command":"move","path":"{paragraph}","to":"/footer[1]"}}]"#),
            "word/document.xml",
        ),
    ] {
        let pending = check(&file, &command);
        let plain = file
            .set(
                "/",
                litchi_ops::Props::from_wire([("trackChanges", "false")]),
            )
            .unwrap();
        let plain = check(&plain, &command);
        for (action, expected) in [("accept", &plain), ("reject", &file)] {
            let reviewed = pending
                .set(
                    "/revision",
                    litchi_ops::Props::from_wire([("action", action)]),
                )
                .unwrap();
            assert_eq!(
                kinds(&reviewed, part),
                kinds(expected, part),
                "{action} {command}"
            );
            assert_eq!(reviewed.query("revision").unwrap().count(), 0);
        }
    }
}
