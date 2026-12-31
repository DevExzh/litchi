#![cfg(feature = "rtf")]

use litchi_core::FileFormat;
use litchi_ops::{
    BatchItem, BatchMode, File, Key, NewNode, Placement, Props, create, open_bytes, view::Mode,
};

const MIXED: &str = concat!(
    r"{\rtf1\ansi{\*\private untouched}\pard First\par",
    r"\trowd\cellx1000\pard\intbl A\cell\row",
    r"{\pard\v\par }\trowd\cellx1000\pard\intbl B\cell\row",
    r"\pard Second\par\pard Third\par}",
);

fn check(file: &File, item: BatchItem<'_>, expected: &str) {
    let single = file.apply(&item).unwrap();
    assert_eq!(single.file().view(Mode::Text).unwrap(), expected);
    let bytes = single.file().to_bytes().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let batch = file.batch([item.clone()], mode).unwrap();
        assert_eq!(batch.file().to_bytes().unwrap(), bytes);
        let undo = batch.patch().inverse().apply(batch.file()).unwrap();
        assert_eq!(undo.to_bytes().unwrap(), file.to_bytes().unwrap());
        let dump = single.file().dump().unwrap();
        let replay = create(FileFormat::Rtf)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        assert_eq!(replay.file().view(Mode::Text).unwrap(), expected);
    }
}

#[test]
fn mixed_siblings_resolve_both_sides_of_a_shared_paragraph_position() {
    let f = open_bytes(MIXED.as_bytes()).unwrap();
    let mut item = BatchItem::new("add");
    item.parent = Some("/body".into());
    item.kind = Some("p".into());
    item.props = Some(Props::new().with(Key::wire("text"), "New"));
    item.after = Some("/body/p[1]".into());
    check(&f, item.clone(), "First\nNew\nA\nB\nSecond\nThird\n");
    item.after = Some("/body/tbl[1]".into());
    check(&f, item.clone(), "First\nA\nNew\nB\nSecond\nThird\n");
    item.kind = Some("table".into());
    item.props = Some(Props::new().with(Key::wire("data"), "New"));
    check(&f, item.clone(), "First\nA\nNew\nB\nSecond\nThird\n");
    item.kind = None;
    item.props = None;
    item.from = Some("/body/tbl[2]".into());
    check(&f, item.clone(), "First\nA\nB\nB\nSecond\nThird\n");
    item.from = Some("/body/p[3]".into());
    check(&f, item, "First\nA\nThird\nB\nSecond\nThird\n");
    let mut mov = BatchItem::new("move");
    mov.path = Some("/body/p[1]".into());
    mov.before = Some("/body/p[2]".into());
    check(&f, mov.clone(), "A\nB\nFirst\nSecond\nThird\n");
    mov.path = Some("/body/p[3]".into());
    check(&f, mov.clone(), "First\nA\nB\nThird\nSecond\n");
    mov.path = Some("/body/tbl[2]".into());
    mov.before = Some("/body/p[1]".into());
    check(&f, mov, "B\nFirst\nA\nSecond\nThird\n");
}

#[test]
fn placements_at_body_edges_and_next_to_nested_rows() {
    let src = concat!(
        r"{\rtf1\ansi\trowd\cellx5000\pard\intbl\itap1 Outer\par",
        r"{\pard\intbl\itap2 Inner\nestcell}{\*\nesttableprops\itap2\trowd\cellx800\nestrow}",
        r"{\nonesttables\par}\pard\intbl\itap1 Last\cell\row\pard Finish\par}",
    );
    let file = open_bytes(src.as_bytes()).unwrap();
    let dump = file.dump().unwrap();
    assert_eq!(
        dump.warnings()
            .iter()
            .filter(|w| w.message().contains("nested RTF tables"))
            .count(),
        1
    );
    let first = file
        .add(
            "/body",
            NewNode::wire("p")
                .at(Placement::Start)
                .prop(Key::wire("text"), "Start")
                .prop(Key::wire("bold"), true),
        )
        .unwrap();
    assert_eq!(first.path.to_string(), "/body/p[1]");
    let text = |f: &File| {
        f.view(Mode::Text)
            .unwrap()
            .split_whitespace()
            .collect::<String>()
    };
    assert_eq!(text(&first.file), "StartOuterInnerLastFinish");
    let end = first.file.move_to("/body/tbl[1]", Placement::End).unwrap();
    assert_eq!(text(&end), "StartFinishOuterInnerLast");
    let swap = end.swap("/body/tbl[1]", "/body/p[1]").unwrap();
    assert_eq!(text(&swap), "OuterInnerLastFinishStart");
    let added = swap
        .add(
            "/body",
            NewNode::wire("table")
                .at(Placement::Start)
                .prop(Key::wire("data"), "Top"),
        )
        .unwrap();
    assert_eq!(added.path.to_string(), "/body/tbl[1]");
    assert_eq!(text(&added.file), "TopOuterInnerLastFinishStart");
}

#[test]
fn native_word_rows_move_as_one_and_keep_their_source() {
    let src = include_bytes!("../../../test-data/microsoft-office/word/word-rtf-table-grid.rtf");
    let file = open_bytes(src.as_slice()).unwrap();
    let table = "/body/tbl[1]";
    let inserted = file
        .add(
            "/body",
            NewNode::wire("p")
                .prop(Key::wire("text"), "Next")
                .at(Placement::after("/body/p[2]").unwrap()),
        )
        .unwrap();
    assert!(
        inserted
            .file
            .view(Mode::Text)
            .unwrap()
            .contains("Next\nKey\tValue")
    );
    let moved = file.move_to(table, Placement::Start).unwrap();
    assert!(
        moved
            .view(Mode::Text)
            .unwrap()
            .starts_with("Key\tValue\nRTF_CELL_006\t42\n")
    );
    let copy = file
        .add(
            "/body",
            NewNode::copy_from(table).at(Placement::before(table).unwrap()),
        )
        .unwrap();
    assert_eq!(
        copy.file
            .view(Mode::Text)
            .unwrap()
            .matches("RTF_CELL_006")
            .count(),
        2
    );
}

#[test]
fn deleted_table_mark_is_tracked_but_does_not_advance_a_body_path() {
    let mark = r"{\pard\plain\deleted\revauth1\par}";
    let src = MIXED.replace(r"{\pard\v\par }", mark);
    let file = open_bytes(src.as_bytes()).unwrap();
    let mut find = BatchItem::new("set");
    find.path = Some("/".into());
    find.props = Some(
        Props::new()
            .with(Key::wire("find"), "Second")
            .with(Key::wire("replace"), "Next"),
    );
    let mut run = BatchItem::new("set");
    run.path = Some("/body/p[2]/r[1]".into());
    run.props = Some(Props::new().with(Key::wire("text"), "Next"));
    let mut add = BatchItem::new("add");
    add.parent = Some("/body".into());
    add.kind = Some("p".into());
    add.props = Some(Props::new().with(Key::wire("text"), "End"));
    let mut remove = BatchItem::new("remove");
    remove.path = Some("/body/p[2]".into());
    for (item, expected) in [
        (find, "First\nA\nB\nNext\nThird\n"),
        (run, "First\nA\nB\nNext\nThird\n"),
        (add, "First\nA\nB\nSecond\nThird\nEnd\n"),
        (remove, "First\nA\nB\nThird\n"),
    ] {
        let result = file.apply(&item).unwrap();
        let bytes = result.file().to_bytes().unwrap();
        assert!(String::from_utf8_lossy(&bytes).contains(mark));
        let package = litchi_rtf::Package::from_bytes(&bytes).unwrap();
        assert_eq!(package.revisions().len(), 1);
        assert_eq!(package.revisions()[0].content, "\n");
        check(&file, item, expected);
    }
}

#[test]
fn text_before_a_row_is_in_its_first_cell_and_keeps_a_separate_source_range() {
    let input =
        br"{\rtf1\ansi Before\par Lead \trowd\cellx1000\pard\intbl A\cell\row\pard After\par}";
    let file = open_bytes(input.as_slice()).unwrap();
    assert_eq!(file.view(Mode::Text).unwrap(), "Before\nLead A\nAfter\n");
    let cell = "/body/tbl[1]/tr[1]/tc[1]";
    let set = |text| {
        file.set(cell, Props::new().with(Key::wire("text"), text))
            .unwrap()
    };
    assert_eq!(set("Lead A").to_bytes().unwrap(), input);
    assert_eq!(set("New").view(Mode::Text).unwrap(), "Before\nNew\nAfter\n");
    let run = file
        .set(
            "/body/p[2]/r[1]",
            Props::new().with(Key::wire("text"), "End"),
        )
        .unwrap();
    assert_eq!(run.view(Mode::Text).unwrap(), "Before\nLead A\nEnd\n");
    let separate = MIXED.replace(r"{\pard\v\par }", r"\pard\sect\sectd ");
    assert_eq!(
        open_bytes(separate.as_bytes())
            .unwrap()
            .query("tbl")
            .unwrap()
            .count(),
        2
    );
}

#[test]
fn field_table_text_stays_inside_its_result() {
    let src = concat!(
        r"{\rtf1 Before {\field{\*\fldinst HYPERLINK http://example.org/}{\fldrslt Start\par",
        r"\trowd\cellx1200\cellx2400\pard\intbl Red\cell Blue\cell\row\pard End}} after\par Next\par}",
    );
    let file = open_bytes(src.as_bytes()).unwrap();
    let expected = "Before Start\nRed\tBlue\nEnd after";
    assert_eq!(
        file.view(Mode::Text).unwrap(),
        format!("{expected}\nNext\n")
    );
    let json = serde_json::to_value(file.view_json(Mode::Text).unwrap()).unwrap();
    assert_eq!(json["elements"][0]["text"], expected);
    assert_eq!(file.to_bytes().unwrap(), src.as_bytes());
}

#[test]
fn moving_the_only_paragraph_between_tables_keeps_two_grids() {
    let src = MIXED.replace(r"{\pard\v\par }", r"\pard Between\par ");
    let file = open_bytes(src.as_bytes()).unwrap();
    let moved = file.move_to("/body/p[2]", Placement::Start).unwrap();
    assert_eq!(moved.query("tbl").unwrap().count(), 2);
    assert_eq!(
        moved.view(Mode::Text).unwrap(),
        "Between\nFirst\nA\nB\nSecond\nThird\n"
    );
    let mut item = BatchItem::new("add");
    item.parent = Some("/body".into());
    item.kind = Some("p".into());
    item.props = Some(Props::new().with(Key::wire("text"), "Middle"));
    item.index = Some(2);
    check(
        &moved,
        item,
        "Between\nFirst\nMiddle\nA\nB\nSecond\nThird\n",
    );
}

#[test]
fn a_preceding_literal_belongs_to_its_original_row() {
    let src = concat!(
        r"{\rtf1\ansi\pard Lead \trowd\cellx1200\pard\intbl A\cell\row",
        r"\trowd\cellx1200\pard\intbl B\cell\row\pard End\par}",
    );
    let file = open_bytes(src.as_bytes()).unwrap();
    let added = file
        .add("/body/tbl[1]", NewNode::wire("tr").at(Placement::Start))
        .unwrap();
    assert_eq!(added.file.view(Mode::Text).unwrap(), "\nLead A\nB\nEnd\n");
    let removed = file.remove("/body/tbl[1]/tr[1]").unwrap();
    assert_eq!(removed.view(Mode::Text).unwrap(), "B\nEnd\n");
}

#[test]
fn a_legacy_byte_before_a_table_does_not_require_utf8_for_list_labels() {
    let src = b"{\\rtf1\\ansi\\ansicpg1252\\pard caf\xe9\\par\\trowd\\cellx1800\\pard\\intbl Cell\\cell\\row\\pard End\\par}";
    let file = open_bytes(src.as_slice()).unwrap();
    let insert = NewNode::wire("p")
        .prop(Key::wire("text"), "New")
        .at(Placement::after("/body/p[1]").unwrap());
    let added = file.add("/body", insert).unwrap();
    assert_eq!(
        added.file.view(Mode::Text).unwrap(),
        "café\nNew\nCell\nEnd\n"
    );
    assert!(
        added
            .file
            .to_bytes()
            .unwrap()
            .starts_with(b"{\\rtf1\\ansi\\ansicpg1252\\pard caf\xe9\\par")
    );
}

#[test]
fn moving_a_bare_paragraph_past_a_floating_table_restores_body_state() {
    let src = concat!(
        r"{\rtf1\ansi\pard\plain Start\par Bare\par",
        r"\trowd\tpvpara\tphmrg\tposx211\cellx1000\pard\intbl A\cell\row",
        r"\pard End\par}",
    );
    let moved = open_bytes(src.as_bytes())
        .unwrap()
        .move_to("/body/p[2]", Placement::before("/body/p[3]").unwrap())
        .unwrap();
    assert_eq!(moved.view(Mode::Text).unwrap(), "Start\nA\nBare\nEnd\n");
}

fn row_after_lead(lead: &str) -> File {
    let src = format!(
        r"{{\rtf1\ansi\pard Alpha\par\pard\qc Beta\par\pard {lead}\trowd\cellx2200\pard\intbl Cell\cell\row\pard Gamma\par\pard Delta\par}}"
    );
    open_bytes(src.into_bytes()).unwrap()
}

// Word can end a section inside a run and start the next one with a grid.
const LEADS: [&str; 3] = [
    r"SecA\sect\sectd ",
    r"{SecA}{\rtlch\fcs1 \af31507 \ltrch\fcs0 \sect }\sectd \ltrsect\linex0 ",
    r"{\b Lead}",
];

#[test]
fn a_move_before_a_grid_never_lands_behind_it() {
    for lead in LEADS {
        let file = row_after_lead(lead);
        let moved = file.move_to("/body/p[2]", Placement::before("/body/tbl[1]").unwrap());
        match moved {
            Ok(next) => {
                let text = next.view(Mode::Text).unwrap();
                assert!(
                    text.find("Beta").unwrap() < text.find("Cell").unwrap(),
                    "{text}"
                );
            },
            Err(e) => assert_eq!(e.code(), litchi_ops::Code::UnsupportedCapability),
        }
    }
}

#[test]
fn moving_to_the_far_side_of_a_grid_can_use_the_paragraph_splice() {
    for lead in LEADS {
        let file = row_after_lead(lead);
        let last = format!("/body/p[{}]", file.query("p").unwrap().count());
        let moved = file
            .edit(|e| e.move_to("/body/p[2]", Placement::before(last.as_str())?))
            .unwrap();
        let text = moved.file().view(Mode::Text).unwrap();
        assert!(text.ends_with("Beta\nDelta\n"), "{text}");
        let undo = moved.patch().inverse().apply(moved.file()).unwrap();
        assert_eq!(undo.to_bytes().unwrap(), file.to_bytes().unwrap());
    }
}

#[test]
fn a_paragraph_moved_away_from_a_word_row_can_be_edited_again() {
    for direction in [r"\ltrrow", r"\rtlrow"] {
        let src = format!(
            r"{{\rtf1\ansi\pard\plain First\par\pard\plain\qc Second{{\par {direction}}}\trowd\cellx2000\pard\plain\intbl\fs22 Cell\cell{{\row}}\pard Third\par Last\par}}"
        );
        let file = open_bytes(src.as_bytes()).unwrap();
        let moved = file
            .move_to("/body/p[2]", Placement::after("/body/p[3]").unwrap())
            .unwrap();
        let mut add = BatchItem::new("add");
        add.parent = Some("/body".into());
        add.kind = Some("p".into());
        add.props = Some(Props::new().with(Key::wire("text"), "New"));
        check(&moved, add, "First\nCell\nThird\nSecond\nLast\nNew\n");
    }
}

#[test]
fn a_deleted_mark_before_a_late_row_definition_is_not_a_body_paragraph() {
    let mark = r"{\deleted\revauthdel1\revdttmdel666961920 \par \ltrrow}";
    let src = format!(
        r"{{\rtf1\ansi\pard First\par\pard Second\par\pard\plain{mark}\pard\intbl Cell\cell\pard\plain\intbl {{\trowd\cellx2000\row}}\pard Last\par}}"
    );
    let file = open_bytes(src.as_bytes()).unwrap();
    let mut insert = BatchItem::new("add");
    insert.parent = Some("/body".into());
    insert.from = Some("/body/p[1]".into());
    insert.before = Some("/body/tbl[1]".into());
    let mut take = BatchItem::new("remove");
    take.path = Some("/body/p[2]".into());
    let mut change = BatchItem::new("set");
    change.path = Some("/body/p[3]/r[1]".into());
    change.props = Some(Props::new().with(Key::wire("text"), "Changed"));
    let mut paragraph = change.clone();
    paragraph.path = Some("/body/p[3]".into());
    let mut find = BatchItem::new("set");
    find.path = Some("/".into());
    find.props = Some(
        Props::new()
            .with(Key::wire("find"), "Last")
            .with(Key::wire("replace"), "Changed"),
    );
    for (item, want) in [
        (insert, "First\nSecond\nFirst\nCell\nLast\n"),
        (take, "First\nCell\nLast\n"),
        (change, "First\nSecond\nCell\nChanged\n"),
        (paragraph, "First\nSecond\nCell\nChanged\n"),
        (find, "First\nSecond\nCell\nChanged\n"),
    ] {
        check(&file, item.clone(), want);
        let bytes = file.apply(item).unwrap().file().to_bytes().unwrap();
        assert_eq!(String::from_utf8_lossy(&bytes).matches(mark).count(), 1);
    }
}

#[test]
fn grouped_word_list_labels_follow_their_items_across_the_row() {
    let src = concat!(
        r"{\rtf1\ansi\pard First{\par {\listtext\pard\plain 1.\tab}}Second{\par \ltrrow}",
        r"\trowd\cellx2000\pard\plain\intbl Cell\cell{\row {\listtext\pard\plain 2.\tab}}",
        r"\pard Third\par\pard Last\par}",
    );
    let file = open_bytes(src.as_bytes()).unwrap();
    let mut item = BatchItem::new("move");
    item.path = Some("/body/p[2]".into());
    item.after = Some("/body/tbl[1]".into());
    check(&file, item.clone(), "First\nCell\nSecond\nThird\nLast\n");
    let moved = file.apply(item).unwrap();
    let bytes = moved.file().to_bytes().unwrap();
    let input = std::str::from_utf8(&bytes).unwrap();
    let (_, tail) = input.split_once(r"\row").unwrap();
    assert!(tail.contains(r"{\listtext\pard\plain 1.\tab}Second"));
    assert!(tail.contains(r"{\listtext\pard\plain 2.\tab}\pard Third"));
    let removed = moved.file().remove("/body/p[4]").unwrap();
    assert_eq!(
        removed.view(Mode::Text).unwrap(),
        "First\nCell\nSecond\nThird\n"
    );
}

#[test]
fn word_row_direction_after_a_paragraph_mark_keeps_the_tracked_break() {
    for direction in [r"\ltrrow", r"\rtlrow"] {
        let mark = format!(
            r"{{\rtlch\fcs1 \af31507 \ltrch\fcs0 \deleted\revauthdel1\revdttmdel666961920 \par {direction}}}"
        );
        let input = format!(
            r"{{\rtf1\ansi\pard Alpha{{\par {direction}}}\trowd\cellx2200\pard\intbl One\cell\row\pard{mark}\trowd\cellx2200\pard\intbl Two\cell\row\pard Beta\par\pard Gamma\par}}"
        );
        let file = open_bytes(input.as_bytes()).unwrap();
        let mut add = BatchItem::new("add");
        add.parent = Some("/body".into());
        add.kind = Some("p".into());
        add.props = Some(Props::new().with(Key::wire("text"), "End"));
        let mut remove = BatchItem::new("remove");
        remove.path = Some("/body/p[2]".into());
        for (item, expected) in [
            (add, "Alpha\nOne\nTwo\nBeta\nGamma\nEnd\n"),
            (remove, "Alpha\nOne\nTwo\nGamma\n"),
        ] {
            check(&file, item.clone(), expected);
            let bytes = file.apply(item).unwrap().file().to_bytes().unwrap();
            assert!(String::from_utf8_lossy(&bytes).contains(&mark));
            let package = litchi_rtf::Package::from_bytes(&bytes).unwrap();
            assert_eq!(package.revisions().len(), 1);
            assert_eq!(package.revisions()[0].content, "\n");
        }
    }
}

#[test]
fn removal_between_word_grids_preserves_each_grid_and_the_deleted_mark() {
    let src = concat!(
        r"{\rtf1\ansi\pard Start{\par \ltrrow}\trowd\cellx1000\pard\intbl One\cell\row",
        r"\pard Between{\par \ltrrow}\trowd\cellx1000\pard\intbl Two\cell\row",
        r"\pard{\deleted\revauthdel1\par}End\par}",
    );
    let file = open_bytes(src.as_bytes()).unwrap();
    let next = file.remove("/body/p[2]").unwrap();
    assert_eq!(next.query("tbl").unwrap().count(), 2);
    assert_eq!(next.view(Mode::Text).unwrap(), "Start\nOne\nTwo\nEnd\n");
    assert!(
        String::from_utf8_lossy(&next.to_bytes().unwrap()).contains(r"{\deleted\revauthdel1\par}")
    );
}

#[test]
fn reordering_blocks_must_not_reverse_paired_bookmark_markers() {
    for (block, target) in [
        (r"\pard {\*\bkmkstart hero}Title\par", "/body/p[2]"),
        (
            r"\trowd\cellx2000\pard\intbl {\*\bkmkstart hero}Inside\cell\row",
            "/body/tbl[1]",
        ),
    ] {
        let input = format!(
            r"{{\rtf1\ansi\pard First\par{block}\pard {{\*\bkmkend hero}}Next\par\pard Last\par}}"
        );
        let file = open_bytes(input.as_bytes()).unwrap();
        let next = if target.contains("tbl") {
            "/body/p[2]"
        } else {
            "/body/p[3]"
        };
        for result in [
            file.move_to(target, Placement::after(next).unwrap()),
            file.move_to(next, Placement::before(target).unwrap()),
            file.swap(target, next),
        ] {
            let error = result.unwrap_err();
            assert_eq!(error.code(), litchi_ops::Code::UnsupportedCapability);
            let litchi_ops::error::Source::RtfEdit(native) = error.leaf() else {
                panic!("{error}")
            };
            assert!(native.to_string().contains("hero"), "{native}");
        }
        assert_eq!(file.to_bytes().unwrap(), input.as_bytes());
    }
}

#[test]
fn first_cell_prefixes_keep_their_source_away_from_body_runs() {
    for (lead, expected) in [
        (r"{\b Lead}", "Lead"),
        ("Lead\r\n", "Lead"),
        (r"One {\b Two} ", "One Two "),
        (r"Caf\'e9 \u20013? x", "Café 中 x"),
        (r"\u20013?", "中"),
        (r"x\tab y", "x\ty"),
        (r"x\line y", "x\ny"),
        (r"x\line ", "x\n"),
        (r"{\*\bkmkstart k}Lead{\*\bkmkend k}", "Lead"),
    ] {
        let file = row_after_lead(lead);
        let shown = format!("Alpha\nBeta\n{expected}Cell\nGamma\nDelta\n");
        assert_eq!(file.view(Mode::Text).unwrap(), shown, "{lead}");
        let next = file
            .set(
                "/body/p[3]/r[1]",
                Props::new().with(Key::wire("text"), "After"),
            )
            .unwrap();
        assert_eq!(
            next.view(Mode::Text).unwrap(),
            shown.replace("Gamma", "After"),
            "{lead}"
        );
        let cell = file
            .set(
                "/body/tbl[1]/tr[1]/tc[1]",
                Props::new().with(Key::wire("text"), "New"),
            )
            .unwrap();
        assert_eq!(
            cell.view(Mode::Text).unwrap(),
            "Alpha\nBeta\nNew\nGamma\nDelta\n",
            "{lead}"
        );
    }
}

#[test]
fn a_field_immediately_before_a_row_belongs_to_the_first_cell() {
    for instruction in [r#"QUOTE "q""#, r#"HYPERLINK "https://example.org""#] {
        let lead = format!(r"{{\field{{\*\fldinst {instruction}}}{{\fldrslt Label}}}}");
        let file = row_after_lead(&lead);
        let text = "Alpha\nBeta\nLabelCell\nGamma\nDelta\n";
        assert_eq!(file.view(Mode::Text).unwrap(), text);
        let json = serde_json::to_value(file.view_json(Mode::Text).unwrap()).unwrap();
        assert_eq!(json["elements"][2]["text"], "LabelCell");
        let package = litchi_rtf::Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
        let field = package.fields().first().unwrap();
        assert_eq!(field.owner, litchi_rtf::FieldOwner::TableCell(1));
        assert_eq!(field.position, 0);
        for error in [
            file.add("/body/tbl[1]", NewNode::wire("tr").at(Placement::Start))
                .unwrap_err(),
            file.remove("/body/tbl[1]").unwrap_err(),
        ] {
            assert_eq!(error.code(), litchi_ops::Code::UnsupportedCapability);
            assert!(
                matches!(error.leaf(), litchi_ops::error::Source::RtfEdit(e) if e.to_string().contains("field"))
            );
        }
        assert!(String::from_utf8_lossy(&file.to_bytes().unwrap()).contains(&lead));
    }
}

#[test]
fn numeric_positions_count_the_table_when_the_section_starts_with_one() {
    let file =
        row_after_lead(r"{SecA}{\rtlch\fcs1 \af31507 \ltrch\fcs0 \sect }\sectd \ltrsect\linex0 ");
    let mut item = BatchItem::new("move");
    item.path = Some("/body/p[2]".into());
    item.index = Some(3);
    let moved = file.apply(&item).unwrap();
    assert!(
        moved
            .file()
            .view(Mode::Text)
            .unwrap()
            .ends_with("Cell\nBeta\nDelta\n")
    );
    item.index = Some(2);
    let result = file.apply(item);
    match result {
        Ok(change) => assert!(
            change
                .file()
                .view(Mode::Text)
                .unwrap()
                .ends_with("Beta\nCell\nDelta\n")
        ),
        Err(error) => assert_eq!(error.code(), litchi_ops::Code::UnsupportedCapability),
    }
}

#[test]
fn removing_a_table_preserves_physical_line_endings_outside_the_row() {
    for newline in ["\n", "\r\n"] {
        let input = format!(
            "{{\\rtf1{newline}\\trowd\\cellx1000\\pard\\intbl A\\cell\\row{newline}\\pard\\plain\\par}}"
        );
        let file = open_bytes(input.as_bytes()).unwrap();
        let removed = file.remove("/body/tbl[1]").unwrap();
        let expected = format!("{{\\rtf1{newline}{newline}\\pard\\plain\\par}}");
        assert_eq!(removed.to_bytes().unwrap(), expected.as_bytes());
    }
}

// The table and empty mark do not expose character runs. Read a probe at
// the same position as a regular text run to check the inherited properties.
fn inherited_at(
    file: &File,
    marker: &str,
) -> (String, u16, bool, Option<litchi_rtf::color::Value>, u16) {
    let bytes = file.to_bytes().unwrap();
    let input = std::str::from_utf8(&bytes).unwrap();
    let (before, _) = input.split_once(marker).unwrap();
    let probe = format!(r"{before}\pard {{Probe\par}}}}");
    let doc = litchi_rtf::Package::from_bytes(probe.as_bytes()).unwrap();
    let run = doc
        .body()
        .paragraphs()
        .last()
        .unwrap()
        .runs()
        .last()
        .unwrap();
    assert_eq!(run.text(), "Probe");
    let format = run.format();
    (
        format.font().map_or("", |font| font.name()).to_owned(),
        format.size().get(),
        format.bold(),
        format.foreground(),
        format.kerning_half_points(),
    )
}

const FONT_BODY: &str = concat!(
    r"{\rtf1\ansi{\fonttbl{\f0 Arial;}{\f1 Georgia;}}",
    r"{\colortbl;\red0\green0\blue255;\red144\green0\blue0;}",
    r"{\header\pard\plain\f0\fs36 Header\par}",
    r"\pard\plain\f0\fs56\b\cf1 Head\par ",
    r"\pard\plain\f1\fs22\cf2\kerning4 Body\par ",
    r"\trowd\cellx2000\pard\intbl Cell\cell\row ",
    r"\pard\qc{\par}\pard\plain End\par}",
);

#[test]
fn tables_keep_their_character_state_on_both_sides_of_a_splice() {
    let f = open_bytes(FONT_BODY.as_bytes()).unwrap();
    let at = r"\trowd\cellx2000";
    let want = inherited_at(&f, at);
    assert_eq!(
        (&*want.0, want.1, want.2, want.4),
        ("Georgia", 22, false, 4)
    );
    for next in [
        f.move_to("/body/tbl[1]", Placement::Start).unwrap(),
        f.move_to("/body/tbl[1]", Placement::before("/body/p[2]").unwrap())
            .unwrap(),
        f.swap("/body/p[1]", "/body/tbl[1]").unwrap(),
        f.move_to("/body/p[1]", Placement::before("/body/tbl[1]").unwrap())
            .unwrap(),
        f.add(
            "/body",
            NewNode::copy_from("/body/p[1]").at(Placement::after("/body/p[2]").unwrap()),
        )
        .unwrap()
        .file,
        f.remove("/body/p[2]").unwrap(),
    ] {
        assert_eq!(inherited_at(&next, at), want);
    }
}

#[test]
fn empty_marks_keep_their_font_when_their_neighbour_leaves_or_arrives() {
    let f = open_bytes(FONT_BODY.as_bytes()).unwrap();
    let at = r"\pard\qc{\par}";
    let want = inherited_at(&f, at);
    for next in [
        f.move_to("/body/p[3]", Placement::Start).unwrap(),
        f.move_to("/body/p[1]", Placement::before("/body/p[3]").unwrap())
            .unwrap(),
        f.move_to("/body/tbl[1]", Placement::Start).unwrap(),
        f.add(
            "/body",
            NewNode::copy_from("/body/p[1]").at(Placement::after("/body/tbl[1]").unwrap()),
        )
        .unwrap()
        .file,
    ] {
        assert_eq!(inherited_at(&next, at), want);
    }
}

#[test]
fn first_body_controls_can_inherit_a_font_before_the_first_paragraph_reset() {
    let input = FONT_BODY
        .replace(
            r"\pard\plain\f0\fs56\b\cf1 Head",
            r"\f0\fs56\b\cf1\pard Head",
        )
        .replace(
            r"\pard\plain\f1\fs22\cf2\kerning4 Body",
            r"\pard\plain Body",
        );
    let file = open_bytes(input.as_bytes()).unwrap();
    let moved = file.move_to("/body/tbl[1]", Placement::Start).unwrap();
    assert_eq!(
        inherited_at(&moved, r"\trowd\cellx2000"),
        inherited_at(&file, r"\trowd\cellx2000")
    );
}

#[test]
fn removing_a_grid_preserves_the_font_of_the_next_empty_mark() {
    let input = FONT_BODY.replace(r"\pard\intbl", r"\pard\plain\f0\fs30\b\cf1\intbl");
    let file = open_bytes(input.as_bytes()).unwrap();
    let at = r"\pard\qc{\par}";
    let want = inherited_at(&file, at);
    assert_eq!((want.1, want.2), (30, true));
    let removed = file.remove("/body/tbl[1]").unwrap();
    assert_eq!(inherited_at(&removed, at), want);
}

#[test]
fn removing_consecutive_rows_keeps_the_last_rows_font_on_the_empty_mark() {
    let src = FONT_BODY.replace(
        r"\pard\intbl Cell\cell\row ",
        concat!(
            r"\pard\plain\f0\fs30\b\cf1\intbl A\cell\row ",
            r"\pard\plain\f0\fs30\b\cf1\intbl B\cell{\trowd\cellx2000\row }",
        ),
    );
    for input in [&src, &src.replace(r"\row \pard", r"\row \pard\pard")] {
        let file = open_bytes(input.as_bytes()).unwrap();
        let mark = r"\pard\qc{\par}";
        let font = inherited_at(&file, mark);
        assert_eq!((&*font.0, font.1, font.2), ("Arial", 30, true));
        let removed = file.remove("/body/tbl[1]").unwrap();
        assert_eq!(inherited_at(&removed, mark), font);
    }
}

#[test]
fn inserting_before_a_section_keeps_the_spacing_at_its_page_break() {
    let src = concat!(
        r"{\rtf1\ansi\pard\plain\sa200\sl276\slmult1 ",
        r"{\fs24 First\par Before page\page Before section\sect }\sectd ",
        r"\pard\plain{\par }\pard{\fs22\par }}",
    );
    let f = open_bytes(src.as_bytes()).unwrap();
    for next in [
        f.add(
            "/body",
            NewNode::copy_from("/body/p[3]").at(Placement::after("/body/p[1]").unwrap()),
        )
        .unwrap()
        .file,
        f.move_to("/body/p[3]", Placement::before("/body/p[2]").unwrap())
            .unwrap(),
    ] {
        // Read the paragraph at the page break before the next section's reset.
        let bytes = next.to_bytes().unwrap();
        let (prefix, _) = std::str::from_utf8(&bytes)
            .unwrap()
            .split_once(r"\page")
            .unwrap();
        let probe = format!(r"{prefix}\par}}}}");
        let doc = litchi_rtf::Package::from_bytes(probe.as_bytes()).unwrap();
        let p = doc.body().paragraphs().last().unwrap();
        assert_eq!(p.to_text(), "Before page");
        let s = p.format().spacing();
        assert_eq!((s.after, s.line, s.line_multiple), (200, 276, true));
    }
}

#[test]
fn a_full_format_replay_does_not_duplicate_the_character_reset() {
    let input = concat!(
        r"{\rtf1\ansi\pard\plain\qc\fs32 A\par \pard B\par C\par ",
        r"\trowd\cellx2000\pard\plain\intbl Cell\cell\row \pard End\par}",
    );
    let f = open_bytes(input.as_bytes()).unwrap();
    for next in [
        f.move_to("/body/p[1]", Placement::after("/body/p[2]").unwrap())
            .unwrap(),
        f.swap("/body/p[1]", "/body/p[2]").unwrap(),
    ] {
        let bytes = next.to_bytes().unwrap();
        assert!(
            bytes.starts_with(br"{\rtf1\ansi\pard \plain \qc \fs32 \pard B\par "),
            "{}",
            String::from_utf8_lossy(&bytes)
        );
    }
}

#[test]
fn a_reset_before_the_next_mark_or_list_item_needs_no_extra_controls() {
    let input = concat!(
        r"{\rtf1\ansi\pard\plain\fs32 A\par ",
        r"\trowd\cellx2000\pard\plain\intbl\fs28 B\cell\row ",
        r"\pard \pard\plain C\par}",
    );
    let file = open_bytes(input.as_bytes()).unwrap();
    let removed = file.remove("/body/tbl[1]").unwrap();
    let bytes = removed.to_bytes().unwrap();
    assert!(!String::from_utf8_lossy(&bytes).contains(r"\fs28"));

    let list = r"{\listtext\pard\plain 1.\tab}\pard\plain Item\par ";
    let src = format!(r"{{\rtf1\ansi{list}\pard\plain\b Bold\par \pard\plain End\par}}");
    let file = open_bytes(src.into_bytes()).unwrap();
    let moved = file
        .move_to("/body/p[1]", Placement::after("/body/p[2]").unwrap())
        .unwrap();
    let bytes = moved.to_bytes().unwrap();
    assert!(String::from_utf8_lossy(&bytes).contains(&format!(r"Bold\par {list}")));
}

#[test]
fn inherited_runs_keep_the_original_paragraph_splice() {
    let input = br"{\rtf1\ansi\pard\plain\fs32 First\par \pard Second\par \pard\plain End\par}";
    let f = open_bytes(input.as_slice()).unwrap();
    assert_eq!(
        f.remove("/body/p[1]").unwrap().to_bytes().unwrap(),
        br"{\rtf1\ansi\pard \plain \fs32 \pard Second\par \pard\plain End\par}"
    );
}

#[test]
fn an_object_before_a_deleted_mark_never_leaves_its_visible_paragraph() {
    let row = r"\trowd\cellx2000\pard\intbl Cell\cell\row";
    let mark = r"{\deleted\revauthdel1\par}";
    for object in [
        r"{\pict\pngblip\picw1\pich1\picwgoal20\pichgoal20 89504e470d0a1a0a}",
        r"{\*\shppict{\pict{\*\picprop\shplid1025{\sp{\sn shapeType}{\sv 75}}}\pngblip 89504e470d0a1a0a}}",
        r"{\super\chftn{\footnote\pard\plain {\super\chftn} Kept note}}",
        r#"{\field{\*\fldinst QUOTE "quoted"}{\fldrslt quoted}}"#,
        r"{\mmath{\*\moMath {\mr x}}}",
    ] {
        for (before, prefix) in [("", "Aa\n"), (row, "Aa\nCell\n")] {
            let head =
                format!(r"{{\rtf1\ansi{{\*\revtbl{{Unknown;}}{{Author;}}}}\pard Aa\par{before}");
            let joined = format!(r"\pard {object}{mark}\pard Bb\par");
            let last = r"\pard Cc\par";
            let source = format!("{head}{joined}{last}}}");
            let file = open_bytes(source.as_bytes()).unwrap();
            let mut remove = BatchItem::new("remove");
            remove.path = Some("/body/p[2]".into());
            let mut mov = BatchItem::new("move");
            mov.path = remove.path.clone();
            mov.after = Some("/body/p[3]".into());
            for (item, tail, expected) in [
                (remove, String::new(), "Cc\n"),
                (mov, joined.clone(), "Cc\nBb\n"),
            ] {
                check(&file, item.clone(), &format!("{prefix}{expected}"));
                assert_eq!(
                    file.apply(&item).unwrap().file().to_bytes().unwrap(),
                    format!("{head}{last}{tail}}}").as_bytes(),
                    "{source}"
                );
            }
        }
    }
}

#[cfg(all(feature = "conversion", feature = "docx"))]
#[test]
fn a_deleted_field_and_a_deleted_mark_before_a_table_survive_paragraph_moves() {
    let field =
        r"{\field{\*\fldinst {\deleted\revauthdel1 PAGE}}{\fldrslt {\deleted\revauthdel1 77}}}";
    let mark = r"{\deleted\revauthdel1\par}";
    let input = format!(
        r"{{\rtf1\ansi{{\*\revtbl{{Unknown;}}{{Ada;}}}}\pard First{field}\par\pard{mark}\trowd\cellx1800\pard\intbl Cell\cell\row\pard Second\par\pard Third\par}}"
    );
    let file = open_bytes(input.as_bytes()).unwrap();
    let mut edit = BatchItem::new("move");
    edit.path = Some("/body/p[3]".into());
    edit.before = Some("/body/p[2]".into());
    check(&file, edit.clone(), "First\nCell\nThird\nSecond\n");
    let moved = file.apply(edit).unwrap();
    let bytes = moved.file().to_bytes().unwrap();
    let source = String::from_utf8_lossy(&bytes);
    assert!(source.contains(field) && source.contains(mark));
    let output = moved.file().convert_to(FileFormat::Docx).unwrap().output;
    let converted = litchi_docx::Package::from_bytes(&output).unwrap();
    let part = converted.part_xml("/word/document.xml").unwrap().unwrap();
    let xml = std::str::from_utf8(&part).unwrap();
    assert!(!xml.contains("instrText") && xml.contains("<w:delText>77</w:delText>"));
}

#[test]
fn consecutive_deleted_marks_keep_the_first_object_with_its_text() {
    let mark = r"{\deleted\par}";
    let picture = r"{\pict\pngblip 89504e470d0a1a0a}";
    for lead in ["", r"\pard "] {
        let first = format!(r"{lead}{picture}{mark}{mark}\pard First\par");
        let src = format!(r"{{\rtf1\ansi{first}\pard Second\par}}");
        let file = open_bytes(src.as_bytes()).unwrap();
        assert_eq!(
            file.remove("/body/p[1]").unwrap().to_bytes().unwrap(),
            br"{\rtf1\ansi\pard Second\par}"
        );
    }
}

#[path = "rtf_edit_positions/row_marks.rs"]
mod row_marks;
