//! Structural placements refer to blocks in the original document.
#![cfg(feature = "doc")]

use litchi_ops::{BatchMode, File, Placement, batch, open_bytes};

const LAYOUT: &[u8] =
    include_bytes!("../../../test-data/microsoft-office/word/word-tables-layout.doc");

fn document(file: &File) -> litchi_doc::Document {
    litchi_doc::Package::from_bytes(&file.to_bytes().unwrap())
        .unwrap()
        .document()
}

fn check_batch(file: &File, json: &str, expected: &File) {
    let ops = batch::from_bytes(json.as_bytes(), &batch::SourceLimits::default()).unwrap();
    let original = file.to_bytes().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let changed = file.batch(&ops, mode).unwrap();
        let bytes = changed.file().to_bytes().unwrap();
        assert!(bytes != original, "{mode:?} {json}");
        assert!(bytes == expected.to_bytes().unwrap(), "{mode:?} {json}");
        let undone = changed.patch().inverse().apply(changed.file()).unwrap();
        assert!(undone.to_bytes().unwrap() == original);
    }
}

#[test]
fn moving_the_same_ordinal_across_a_table_preserves_the_endnote() {
    let file = open_bytes(LAYOUT.to_vec()).unwrap();
    let before = file
        .move_to("/body/p[11]", Placement::after("/body/p[3]").unwrap())
        .unwrap();
    let after = before
        .move_to("/body/p[4]", Placement::before("/body/p[5]").unwrap())
        .unwrap();
    let back = after
        .move_to("/body/p[4]", Placement::after("/body/p[3]").unwrap())
        .unwrap();
    for (file, behind) in [(&after, true), (&before, false), (&back, false)] {
        let doc = document(file);
        let table = doc.tables().unwrap()[0].cp_range().unwrap();
        let notes = doc.endnotes().unwrap();
        assert_eq!(notes.len(), 1);
        assert_eq!(notes[0].reference_position >= table.end(), behind);
        assert_eq!(notes[0].reference_position < table.start(), !behind);
    }
    check_batch(
        &before,
        r#"[{"command":"move","path":"/body/p[4]","before":"/body/p[5]"}]"#,
        &after,
    );
    check_batch(
        &after,
        r#"[{"command":"move","path":"/body/p[4]","after":"/body/p[3]"}]"#,
        &back,
    );
}

#[test]
fn tables_and_paragraphs_paste_on_the_chosen_side_of_section_breaks() {
    use litchi_ops::{NewNode, Props};
    let table = "/body/tbl[1]";
    for kind in [
        "nextPage",
        "continuous",
        "nextColumn",
        "oddPage",
        "evenPage",
    ] {
        let file = open_bytes(LAYOUT.to_vec())
            .unwrap()
            .set("/section[1]", Props::from_wire([("type", kind)]))
            .unwrap();
        for (side, path) in [("after", "/body/p[6]"), ("before", "/body/p[7]")] {
            let placement = || {
                if side == "after" {
                    Placement::after(path).unwrap()
                } else {
                    Placement::before(path).unwrap()
                }
            };
            for copy in [false, true] {
                let changed = if copy {
                    file.add("/body", NewNode::copy_from(table).at(placement()))
                        .unwrap()
                        .file
                } else {
                    file.move_to(table, placement()).unwrap()
                };
                let doc = document(&changed);
                let range = doc.tables().unwrap()[usize::from(copy)].cp_range().unwrap();
                let start = doc.sections()[1].start_cp;
                if side == "after" {
                    assert_eq!(range.end() + 1, start, "{kind} {copy}");
                } else {
                    assert_eq!(range.start(), start);
                }
                let verb = if copy {
                    r#""command":"add","parent":"/body","from""#
                } else {
                    r#""command":"move","path""#
                };
                check_batch(
                    &file,
                    &format!(r#"[{{{verb}:"{table}","{side}":"{path}"}}]"#),
                    &changed,
                );
                let changed = if copy {
                    file.add("/body", NewNode::copy_from("/body/p[11]").at(placement()))
                        .unwrap()
                        .file
                } else {
                    file.move_to("/body/p[11]", placement()).unwrap()
                };
                let doc = document(&changed);
                let note = doc.endnotes().unwrap()[0].reference_position;
                assert_eq!(note < doc.sections()[1].start_cp, side == "after");
            }
        }
        let indexed = document(&file.move_to(table, 6usize).unwrap());
        assert_eq!(
            indexed.tables().unwrap()[0].cp_range().unwrap().start(),
            indexed.sections()[1].start_cp
        );
    }
}

#[test]
fn rows_and_tables_keep_both_sections_when_crossing_in_either_direction() {
    use litchi_core::FileFormat;
    use litchi_ops::{NewNode, Props, create};
    for kind in [
        "nextPage",
        "continuous",
        "nextColumn",
        "oddPage",
        "evenPage",
    ] {
        let add = |file: File, kind: &str, key: &str, value: &str| {
            file.add(
                "/body",
                NewNode::wire(kind)
                    .with_props(Props::from_wire([(key, value)]))
                    .unwrap(),
            )
            .unwrap()
            .file
        };
        let file = add(create(FileFormat::Doc).unwrap(), "table", "data", "Left;L");
        let file = add(file, "section", "type", kind);
        let file = add(file, "paragraph", "text", "Right side");
        let file = add(file, "table", "data", "Right;R");
        let tables = ["/body/tbl[1]", "/body/tbl[2]"];
        let row = |i: usize| format!("{}/tr[1]", tables[i]);
        for (i, j) in [(0, 1), (1, 0)] {
            let src = row(i);
            let moved = file
                .move_to(src.as_str(), Placement::before(row(j).as_str()).unwrap())
                .unwrap();
            let copied = file
                .add(tables[j], NewNode::copy_from(&src).at(Placement::Start))
                .unwrap()
                .file;
            let swapped = file.swap(src.as_str(), row(j).as_str()).unwrap();
            for result in [&moved, &copied, &swapped] {
                let doc = document(result);
                let tables = doc.tables().unwrap();
                assert_eq!(tables.len(), 2);
                assert!(tables[0].cp_range().unwrap().end() < doc.sections()[1].start_cp);
                assert!(tables[1].cp_range().unwrap().start() >= doc.sections()[1].start_cp);
                assert_eq!(
                    tables[j].rows().unwrap()[0].cells().unwrap()[0]
                        .text()
                        .unwrap(),
                    ["Left", "Right"][i]
                );
            }
            for (expected_left, action) in [
                (
                    2 * i,
                    file.move_to(tables[i], Placement::before(tables[j]).unwrap())
                        .unwrap(),
                ),
                (
                    1 + i,
                    file.add(
                        "/body",
                        NewNode::copy_from(tables[i]).at(Placement::after(tables[j]).unwrap()),
                    )
                    .unwrap()
                    .file,
                ),
                (1, file.swap(tables[i], tables[j]).unwrap()),
            ] {
                let doc = document(&action);
                let gap = doc.sections()[1].start_cp;
                let all = doc.tables().unwrap();
                let count = all
                    .iter()
                    .filter(|t| t.cp_range().unwrap().start() < gap)
                    .count();
                assert_eq!(count, expected_left);
                assert!(
                    all.iter()
                        .any(|t| (t.cp_range().unwrap().start() < gap) == (j == 0)
                            && t.rows().unwrap()[0].cells().unwrap()[0].text().unwrap()
                                == ["Left", "Right"][i])
                );
            }
        }
    }
}

#[test]
fn enclosing_bookmark_keeps_both_swapped_paragraphs() {
    let mut b = litchi_doc::Builder::new();
    for label in ["First", "Two", "Three", "Last", "Final"] {
        b.add_paragraph(label).unwrap();
    }
    b.add_bookmark(litchi_doc::BookmarkEntry::new("Multi", 0, 15));
    b.add_bookmark(litchi_doc::BookmarkEntry::new("Outer", 0, 20));
    b.add_bookmark(litchi_doc::BookmarkEntry::new("Inner", 6, 9));
    let file = open_bytes(b.build().unwrap().to_bytes().unwrap()).unwrap();
    for (i, j) in [(1, 2), (2, 1), (1, 3), (2, 3)] {
        let result = file
            .swap(
                format!("/body/p[{i}]").as_str(),
                format!("/body/p[{j}]").as_str(),
            )
            .unwrap();
        let doc = document(&result);
        let names = doc.bookmarks().unwrap();
        let bounds = |name: &str| {
            let m = names.iter().find(|m| m.name == name).unwrap();
            (m.start, m.end)
        };
        assert_eq!(bounds("Multi"), (0, 15));
        assert_eq!(bounds("Outer"), (0, 20));
        let (start, end) = bounds("Inner");
        assert_eq!(&doc.text().unwrap()[start as usize..end as usize], "Two");
        assert_eq!(
            names
                .iter()
                .filter(|m| m.name != "Inner")
                .map(|m| m.name.as_str())
                .collect::<Vec<_>>(),
            ["Multi", "Outer"]
        );
    }
}

#[test]
fn swap_cannot_assume_an_unresolved_bookmark_ends_before_the_selection() {
    let mut b = litchi_doc::Builder::new();
    for label in ["First", "Two", "Three", "Last", "Final"] {
        b.add_paragraph(label).unwrap();
    }
    b.add_bookmark(litchi_doc::BookmarkEntry::new("Multi", 0, 15));
    let mut bytes = b.build().unwrap().to_bytes().unwrap();
    // The only FBKF now points to the terminal CP instead of a bookmark end.
    let start = [0, 0, 0, 0, 28, 0, 0, 0, 0, 0, 0, 0x40];
    let at = bytes.windows(start.len()).position(|w| w == start).unwrap();
    bytes[at + 8] = 1;
    let file = open_bytes(bytes.clone()).unwrap();
    let err = file.swap("/body/p[2]", "/body/p[3]").unwrap_err();
    assert!(err.message().contains("bookmark"), "{err}");
    assert!(file.to_bytes().unwrap() == bytes);
}

#[test]
fn proofing_boundaries_allow_removing_or_moving_the_final_paragraph() {
    let doc =
        open_bytes(include_bytes!("../../../test-data/ole/doc/ThreeColFoot.doc").to_vec()).unwrap();
    let last = "/body/p[10]";
    let moved = doc
        .move_to(last, Placement::before("/body/p[1]").unwrap())
        .unwrap();
    check_batch(
        &doc,
        r#"[{"command":"move","path":"/body/p[10]","before":"/body/p[1]"}]"#,
        &moved,
    );
    let removed = doc.remove(last).unwrap();
    check_batch(
        &doc,
        r#"[{"command":"remove","path":"/body/p[10]"}]"#,
        &removed,
    );
}

#[test]
fn after_a_table_stays_before_an_unlisted_section_mark() {
    use litchi_ops::NewNode;
    let file = open_bytes(LAYOUT.to_vec()).unwrap();
    let copy =
        |at: &'static str| NewNode::copy_from("/body/tbl[1]").at(Placement::before(at).unwrap());
    let file = file
        .add(
            "/body",
            NewNode::copy_from("/body/tbl[1]").at(Placement::after("/body/p[6]").unwrap()),
        )
        .unwrap()
        .file;
    let file = file.add("/body", copy("/body/p[7]")).unwrap().file;
    let after = Placement::after("/body/tbl[2]").unwrap();
    let moved = file.move_to("/body/tbl[1]", after.clone()).unwrap();
    let copied = file
        .add("/body", NewNode::copy_from("/body/tbl[1]").at(after))
        .unwrap()
        .file;
    for (f, count) in [(&moved, 2), (&copied, 3)] {
        let doc = document(f);
        let start = doc.sections()[1].start_cp;
        let tables = doc.tables().unwrap();
        assert_eq!(tables.len(), count + 1);
        assert_eq!(tables[count - 1].cp_range().unwrap().end() + 1, start);
        assert_eq!(tables[count].cp_range().unwrap().start(), start);
    }
}

#[test]
fn removed_paragraphs_clear_only_the_last_copy_of_a_picture() {
    use litchi_ops::{Key, NewNode, create};
    let doc = create(litchi_core::FileFormat::Doc).unwrap();
    let file = doc
        .add(
            "/body/p[1]",
            NewNode::wire("picture").prop(
                Key::wire("src"),
                concat!(
                    env!("CARGO_MANIFEST_DIR"),
                    "/../../test-data/officecli/examples/word/pictures-logo.png"
                ),
            ),
        )
        .unwrap()
        .file;
    let second = file
        .add("/body", NewNode::copy_from("/body/p[1]"))
        .unwrap()
        .file;
    let one = second.remove("/body/p[1]").unwrap();
    assert_eq!(one.query("picture").unwrap().count(), 1);
    let empty = one.remove("/body/p[1]").unwrap();
    assert!(
        document(&empty)
            .data_stream()
            .is_none_or(|data| data.iter().all(|&n| n == 0))
    );
}
