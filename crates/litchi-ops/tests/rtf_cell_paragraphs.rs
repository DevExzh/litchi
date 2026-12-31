//! Cell paragraph addresses and exact-source RTF updates.
#![cfg(feature = "rtf")]

use litchi_core::FileFormat;
use litchi_ops::batch::{Options, Unsupported};
use litchi_ops::{BatchMode, File, ItemResult, NewNode, Props, batch, create, open_bytes};

const WORD: &[u8] =
    include_bytes!("../../../test-data/microsoft-office/word/word-rtf-table-grid.rtf");
const CELL: &str = "/body/tbl[1]/tr[1]/tc[1]";
const P: &str = "/body/tbl[1]/tr[1]/tc[1]/p[1]";
const RUN: &str = "/body/tbl[1]/tr[1]/tc[1]/p[1]/r[1]";
const NEXT: &str = "/body/tbl[1]/tr[1]/tc[2]/p[1]";

fn inputs() -> [File; 2] {
    let added = create(FileFormat::Rtf)
        .unwrap()
        .add(
            "/body",
            NewNode::wire("table")
                .with_props(Props::from_wire([("data", "Key,Value;Item,42")]))
                .unwrap(),
        )
        .unwrap();
    [added.file, open_bytes(WORD.to_vec()).unwrap()]
}

fn text(file: &File, path: &str) -> String {
    let node = file.get(path).unwrap();
    assert_eq!(node.path().to_string(), path);
    node.view().text().unwrap().unwrap().into_owned()
}

fn prop(file: &File, path: &str, key: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .unwrap()
        .to_string()
}

#[test]
fn cell_addresses_keep_their_row_and_column() {
    for file in inputs() {
        assert_eq!(text(&file, RUN), "Key");
        assert_eq!(text(&file, NEXT), "Value");
        let paths = file
            .query("tc > p > r")
            .unwrap()
            .map(|n| n.unwrap().path().to_string())
            .collect::<Vec<_>>();
        assert_eq!(paths.len(), 4);
        assert_eq!(paths[0], RUN);
        assert_eq!(file.query(&format!("{CELL}/p")).unwrap().count(), 1);
        let original = file.to_bytes().unwrap();
        for target in [P, RUN] {
            let same = file
                .set(target, Props::from_wire([("text", "Key")]))
                .unwrap();
            assert!(same.to_bytes().unwrap() == original);
            let changed = file
                .set(target, Props::from_wire([("text", "Changed")]))
                .unwrap();
            assert_eq!(text(&changed, P), "Changed");
            assert_eq!(text(&changed, NEXT), "Value");
            let before = String::from_utf8(original.clone()).unwrap();
            let changed = String::from_utf8(changed.to_bytes().unwrap()).unwrap();
            let (head, tail) = before.split_once("Key").unwrap();
            assert!(changed.starts_with(head) && changed.ends_with(tail));
        }
    }
}

#[test]
fn edit_insert_remove_replay_and_undo() {
    for file in inputs() {
        let json = format!(
            r#"[
            {{"command":"set","path":"{RUN}","props":{{"bold":true,"text":"One"}}}},
            {{"command":"add","parent":"{CELL}","type":"paragraph","props":{{"text":"Two"}}}},
            {{"command":"add","parent":"{P}","type":"run","props":{{"text":"Three","italic":true}}}},
            {{"command":"set","path":"{P}","props":{{"align":"center"}}}}
        ]"#
        );
        let items = batch::from_bytes(json.as_bytes(), &batch::SourceLimits::default()).unwrap();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let changed = file.batch(&items, mode).unwrap();
            assert!(
                changed
                    .patch()
                    .inverse()
                    .apply(changed.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == file.to_bytes().unwrap()
            );
            let saved = open_bytes(changed.file().to_bytes().unwrap()).unwrap();
            assert_eq!(text(&saved, CELL), "OneThree\nTwo");
            assert_eq!(text(&saved, NEXT), "Value");
            assert_eq!(prop(&saved, P, "align"), "center");
            assert_eq!(prop(&saved, NEXT, "align"), "left");
            assert_eq!(prop(&saved, RUN, "bold"), "true");
            let dump = saved.dump().unwrap();
            let replay = create(FileFormat::Rtf)
                .unwrap()
                .batch(dump.items(), mode)
                .unwrap();
            assert_eq!(text(replay.file(), CELL), text(&saved, CELL));
            let removed = saved.remove(&format!("{P}/r[2]")).unwrap();
            let removed = removed.remove(&format!("{CELL}/p[2]")).unwrap();
            assert_eq!(prop(&removed, NEXT, "align"), "left");
            assert_eq!(text(&removed, CELL), "One");
        }
    }
}

#[test]
fn cell_warnings_keep_supported_properties() {
    for file in inputs() {
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
            for props in [
                r#""text":"New","WiDth":"12pt""#,
                r#""WiDth":"12pt","text":"New""#,
            ] {
                let json = format!(r#"[{{"command":"set","path":"{RUN}","props":{{{props}}}}}]"#);
                let items =
                    batch::from_bytes(json.as_bytes(), &batch::SourceLimits::default()).unwrap();
                let result = file.batch_with(&items, &options).unwrap();
                let ItemResult::Applied(item) = &result.value()[0] else {
                    panic!("expected a warning")
                };
                assert_eq!(item.warnings[0].property_wire(), Some("WiDth"));
                assert_eq!(text(result.file(), CELL), "New");
            }
        }
    }
}

#[test]
fn body_queries_and_cell_resets_keep_their_scope() {
    let source = br"{\rtf1\ansi\pard Body\par\trowd\cellx2000\cellx4000\pard\intbl A\par\pard\intbl\yts35 B\cell\pard\intbl\qr Caf\'e9\par Second\cell\row\pard End\par}";
    let file = open_bytes(source.as_slice()).unwrap();
    for query in ["p", "/body/p"] {
        assert_eq!(file.query(query).unwrap().count(), 2);
    }
    assert_eq!(file.query("tc > p").unwrap().count(), 4);
    let next = "/body/tbl[1]/tr[1]/tc[2]";
    for (path, value) in [(next, "Café\nSecond"), (NEXT, "Café")] {
        let same = file.set(path, Props::from_wire([("text", value)])).unwrap();
        assert!(same.to_bytes().unwrap() == source);
    }
    let changed = file
        .set(CELL, Props::from_wire([("text", "New\nLines\nHere")]))
        .unwrap();
    assert_eq!(text(&changed, CELL), "New\nLines\nHere");
    assert_eq!(text(&changed, next), "Café\nSecond");
    assert_eq!(prop(&changed, NEXT, "align"), "right");
    assert_eq!(prop(&changed, &format!("{next}/p[2]"), "align"), "right");
}

#[test]
fn word_can_share_a_run_group_across_two_cell_marks() {
    let src=br"{\rtf1\ansi\trowd\cellx1400\cellx3000\pard\intbl\qc One\par\pard\intbl\ql {\b Two\cell Three\cell }\row}";
    let file = open_bytes(src.as_slice()).unwrap();
    assert_eq!(text(&file, CELL), "One\nTwo");
    assert_eq!(text(&file, &format!("{CELL}/p[2]/r[1]")), "Two");
    assert_eq!(prop(&file, NEXT, "align"), "left");
    assert_eq!(prop(&file, &format!("{NEXT}/r[1]"), "bold"), "true");
    for file in inputs() {
        let cleared = file.remove(P).unwrap();
        assert_eq!(text(&cleared, P), "");
        assert_eq!(text(&cleared, NEXT), "Value");
    }
}

#[test]
fn each_cell_can_revise_its_own_alignment_in_a_batch() {
    for file in inputs() {
        for (path, other) in [(P, NEXT), (NEXT, P)] {
            let json = format!(
                r#"[
                {{"command":"set","path":"{path}","props":{{"align":"center"}}}},
                {{"command":"set","path":"{path}","props":{{"align":"left"}}}},
                {{"command":"set","path":"{path}","props":{{"align":"left"}}}}
            ]"#
            );
            let items =
                batch::from_bytes(json.as_bytes(), &batch::SourceLimits::default()).unwrap();
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let result = file.batch(&items, mode).unwrap();
                assert!(
                    result
                        .value()
                        .iter()
                        .all(|i| matches!(i, ItemResult::Applied(_)))
                );
                assert_eq!(prop(result.file(), path, "align"), "left");
                assert_eq!(prop(result.file(), other, "align"), "left");
                let again = result
                    .file()
                    .set(path, Props::from_wire([("align", "left")]))
                    .unwrap();
                assert!(again.to_bytes().unwrap() == result.file().to_bytes().unwrap());
            }
        }
    }
}

#[test]
fn cell_runs_and_marks_use_the_state_at_their_own_position() {
    let file = open_bytes(
        br"{\rtf1\ansi\fs40 Mid\par
\trowd\cellx1400\cellx3000\pard\intbl\b A\b0\cell B\cell\row
\trowd\cellx1400\cellx3000\intbl A \b x\cell B\cell\row
\trowd\cellx1400\cellx3000\intbl\qc A\par\pard\intbl\qr B\cell C\cell\row
\trowd\cellx1400\cellx3000\intbl D\cell E\cell\row}"
            .as_slice(),
    )
    .unwrap();
    assert_eq!(prop(&file, RUN, "size"), "20pt");
    assert_eq!(prop(&file, &format!("{NEXT}/r[1]"), "bold"), "false");
    assert_eq!(
        prop(&file, "/body/tbl[1]/tr[2]/tc[2]/p[1]/r[1]", "bold"),
        "true"
    );
    assert_eq!(
        prop(&file, "/body/tbl[1]/tr[3]/tc[2]/p[1]", "align"),
        "right"
    );
    assert_eq!(
        prop(&file, "/body/tbl[1]/tr[4]/tc[1]/p[1]", "align"),
        "right"
    );
}

#[test]
fn queries_include_every_cell_even_when_the_mark_group_spans_cells() {
    for src in [
        br"{\rtf1\trowd\cellx1400\cellx3000\pard\plain\intbl {A}{\fs20 \cell \cell }\row}"
            .as_slice(),
        br"{\rtf1\trowd\cellx1400\cellx3000\pard\plain\intbl {A}{\b B}{\b\cell C\cell }\row}",
        br"{\rtf1{\header\trowd\cellx1000\intbl Header\cell\row}\pard Body\par}",
        include_bytes!("../../../test-data/microsoft-office/word/word-tables-layout.rtf"),
        include_bytes!("../../../test-data/rtf/table-cell-vertical-merge.rtf"),
    ] {
        let f = open_bytes(src).unwrap();
        let mut count = 0;
        for n in f.query("tc").unwrap() {
            let cell = n.unwrap();
            let path = cell.path().to_string();
            let mut paras = Vec::new();
            for (i, p) in cell.children().enumerate() {
                let p = p.unwrap();
                let pp = format!("{path}/p[{}]", i + 1);
                assert_eq!(p.path().to_string(), pp);
                paras.push(text(&f, &pp));
            }
            assert!(!paras.is_empty(), "{path}");
            count += paras.len();
            assert_eq!(paras.join("\n"), text(&f, &path));
        }
        assert!(count > 0);
        assert_eq!(f.query("tc > p").unwrap().count(), count);
    }
}

#[test]
fn editing_an_inheriting_cell_keeps_its_other_properties_and_neighbours() {
    let f=open_bytes(br"{\rtf1\ansi\trowd\cellx1000\cellx2000\cellx3000\pard\plain\intbl \b A\b0\cell B\cell C\cell\row}".as_slice()).unwrap();
    let other = "/body/tbl[1]/tr[1]/tc[3]/p[1]/r[1]";
    let r = format!("{NEXT}/r[1]");
    let changed = f.set(&r, Props::from_wire([("size", "20pt")])).unwrap();
    assert_eq!(prop(&changed, &r, "bold"), "false");
    assert_eq!(prop(&changed, &r, "size"), "20pt");
    assert_eq!(prop(&changed, other, "bold"), "false");
    let changed = f.set(P, Props::from_wire([("align", "center")])).unwrap();
    assert_eq!(prop(&changed, &r, "bold"), "false");
    let f=open_bytes(br"{\rtf1\ansi\trowd\cellx1000\cellx2000\pard\intbl\qr\b\fs40 A\cell B\cell\row\trowd\cellx1000\cellx2000\intbl C\cell D\cell\row}".as_slice()).unwrap();
    let p = "/body/tbl[1]/tr[2]/tc[1]/p[1]";
    let changed = f.set(p, Props::from_wire([("align", "center")])).unwrap();
    assert_eq!(prop(&changed, p, "align"), "center");
    assert_eq!(prop(&changed, &format!("{p}/r[1]"), "size"), "20pt");
    assert_eq!(prop(&changed, &format!("{p}/r[1]"), "bold"), "true");
    assert_eq!(
        prop(&changed, "/body/tbl[1]/tr[2]/tc[2]/p[1]", "align"),
        "right"
    );
}

#[test]
fn word_cells_keep_their_character_state_after_paragraph_changes() {
    let f = open_bytes(
        include_bytes!("../../../test-data/rtf/table-cell-vertical-merge.rtf").as_slice(),
    )
    .unwrap();
    let changed = f.remove(P).unwrap();
    let r = format!("{NEXT}/r[1]");
    assert_eq!(prop(&changed, &r, "bold"), "false");
    let bold = f.set(&r, Props::from_wire([("bold", "true")])).unwrap();
    assert_ne!(bold.to_bytes().unwrap(), f.to_bytes().unwrap());
    assert_eq!(prop(&bold, &r, "bold"), "true");
    let f = open_bytes(
        include_bytes!(
            "../../../test-data/libreoffice-core/sw/qa/extras/rtfexport/data/FWDP90_min.rtf"
        )
        .as_slice(),
    )
    .unwrap();
    let added = f
        .add(
            CELL,
            NewNode::wire("paragraph")
                .with_props(Props::from_wire([("text", "Tax")]))
                .unwrap(),
        )
        .unwrap();
    assert_eq!(prop(&added.file, &r, "size"), "9pt");
    assert_eq!(prop(&added.file, &r, "color"), prop(&f, &r, "color"));
}

#[test]
fn empty_cell_text_is_delimited_after_table_controls() {
    for src in [
        br"{\rtf1\trowd\cellx1000\cellx2000\pard\intbl\cell\cell\row}".as_slice(),
        br"{\rtf1\trowd\cellx1000\cellx2000\pard\plain\intbl {A}{\fs20 \cell \cell }\row}",
        br"{\rtf1\trowd\cellx1000\cellx2000\pard\plain\intbl {A}{\b B}{\b\cell C\cell }\row}",
    ] {
        let f = open_bytes(src).unwrap();
        for path in [NEXT, P] {
            let changed = f.set(path, Props::from_wire([("text", "NEW")])).unwrap();
            assert_eq!(text(&changed, path), "NEW");
        }
    }
}

#[test]
fn changing_the_run_before_a_field_moves_only_that_field() {
    let f=open_bytes(br#"{\rtf1\trowd\cellx1000\cellx2000\pard\intbl See {\field{\*\fldinst HYPERLINK "http://x.y/"}{\fldrslt link}} end\cell Page {\field{\*\fldinst PAGE}{\fldrslt 1}}\cell\row}"#.as_slice()).unwrap();
    for value in ["Look here ", ""] {
        let edited = if value.is_empty() {
            f.remove(RUN)
        } else {
            f.set(RUN, Props::from_wire([("text", value)]))
        }
        .unwrap();
        assert_eq!(text(&edited, NEXT), text(&f, NEXT));
        assert_eq!(text(&edited, P), format!("{value} end"));
        assert!(
            String::from_utf8(edited.to_bytes().unwrap())
                .unwrap()
                .contains(r#"{\field{\*\fldinst HYPERLINK "http://x.y/"}{\fldrslt link}}"#)
        );
    }
}

#[test]
fn unsupported_cell_properties_keep_their_reason_and_spelling() {
    let src=br"{\rtf1\trowd\cellx1000\pard\intbl A{\revised\revauth0 new}{\deleted\revauthdel0 old} z\cell\row}";
    let f = open_bytes(src.as_slice()).unwrap();
    let e = f.set(RUN, Props::from_wire([("TeXt", "New")])).unwrap_err();
    assert!(e.message().contains("tracked"), "{}", e.message());
    assert_eq!(e.property_wire(), Some("TeXt"));
}

#[test]
fn removing_a_paragraph_preserves_the_preceding_cell_word() {
    let f = open_bytes(
        include_bytes!(
            "../../../test-data/libreoffice-core/sw/qa/extras/rtfexport/data/btlr-cell.rtf"
        )
        .as_slice(),
    )
    .unwrap();
    let edited = f.remove(NEXT).unwrap();
    assert_eq!(text(&edited, NEXT), "BBB2.");
    assert_eq!(text(&edited, CELL), "AAA1.\nAAA2.");
    assert_eq!(text(&edited, "/body/tbl[1]/tr[1]/tc[3]"), "CCC1.\nCCC2.");
}

#[test]
fn a_nested_table_is_readable_and_named_when_it_blocks_editing() {
    let src=br"{\rtf1\trowd\cellx5000\pard\intbl Outer\par\pard\intbl\itap2 Inner\nestcell{\*\nesttableprops\itap2\trowd\cellx1000\nestrow}\pard\intbl\itap1 Tail\cell\row}";
    let f = open_bytes(src.as_slice()).unwrap();
    assert_eq!(text(&f, P), "Outer");
    assert_eq!(text(&f, &format!("{CELL}/p[2]")), "Tail");
    let error = f.set(P, Props::from_wire([("TeXt", "New")])).unwrap_err();
    assert_eq!(error.code(), litchi_ops::Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some("TeXt"));
    assert!(
        error.message().contains("nested table"),
        "{}",
        error.message()
    );
}

#[test]
fn a_trailing_row_direction_group_stays_outside_the_next_cell() {
    let f = open_bytes(WORD).unwrap();
    let path = "/body/tbl[1]/tr[2]/tc[1]/p[1]";
    let edited = f.set(path, Props::from_wire([("text", "First")])).unwrap();
    assert_eq!(text(&edited, path), "First");
    assert_eq!(text(&edited, P), text(&f, P));
}

#[test]
fn a_unicode_control_has_the_same_run_when_read_and_edited() {
    let f = open_bytes(
        br"{\rtf1\ansi\trowd\cellx1000\pard\intbl Text\u20320? End\cell\row}".as_slice(),
    )
    .unwrap();
    let path = "/body/tbl[1]/tr[1]/tc[1]/p[1]/r[2]";
    assert_eq!(text(&f, path), "你");
    let edited = f.set(path, Props::from_wire([("text", "you")])).unwrap();
    assert_eq!(text(&edited, P), "Textyou End");
}

#[test]
fn removing_the_first_paragraph_keeps_the_table_entry_control() {
    let f = open_bytes(
        include_bytes!(
            "../../../test-data/libreoffice-core/sw/qa/extras/rtfexport/data/btlr-cell.rtf"
        )
        .as_slice(),
    )
    .unwrap();
    let edited = f.remove(P).unwrap();
    assert_eq!(text(&edited, P), "AAA2.");
    assert_eq!(text(&edited, NEXT), "BBB1.");
}

#[test]
fn a_group_ending_in_the_next_cell_suggests_setting_that_cell_text() {
    let source = br"{\rtf1\trowd\cellx1000\cellx2000\pard\intbl {\b A\cell B} x\cell\row}";
    let file = open_bytes(source.as_slice()).unwrap();
    let second = "/body/tbl[1]/tr[1]/tc[2]";
    for path in [NEXT, &format!("{NEXT}/r[1]")] {
        let error = file
            .set(path, Props::from_wire([("TeXt", "New")]))
            .unwrap_err();
        assert_eq!(error.property_wire(), Some("TeXt"));
        assert!(
            error.message().contains("set text on the whole cell"),
            "{}",
            error.message()
        );
    }
    let changed = file
        .set(second, Props::from_wire([("text", "New")]))
        .unwrap();
    assert_eq!(text(&changed, NEXT), "New");
    assert_eq!(text(&changed, P), "A");
    assert_eq!(prop(&changed, RUN, "bold"), "true");
}

#[test]
fn a_cell_run_never_selects_the_same_numbered_body_run_for_placement() {
    use litchi_ops::Placement;
    let src=br"{\rtf1\ansi Body {\b two}\par Second\par \trowd\cellx1000\cellx2000\pard\intbl A{\b x}\cell B\cell\row\pard End\par}";
    let file = open_bytes(src.as_slice()).unwrap();
    let body = "/body/p[1]/r[1]";
    let para = "/body/p[1]";
    let other = format!("{NEXT}/r[1]");
    for (left, right) in [
        (RUN, body),
        (body, RUN),
        (RUN, &other),
        (P, para),
        (para, P),
    ] {
        assert!(file.swap(left, right).is_err());
        for placement in [Placement::before(right), Placement::after(right)] {
            assert!(file.move_to(left, placement.unwrap()).is_err());
        }
    }
    for (from, to) in [(RUN, para), (body, P), (RUN, NEXT), (P, "/body")] {
        assert!(file.move_to(from, Placement::inside(to).unwrap()).is_err());
    }
    let add = |parent: &str, before: &str| {
        file.add(
            parent,
            NewNode::wire("run")
                .with_props(Props::from_wire([("text", "Here")]))
                .unwrap()
                .at(Placement::before(before).unwrap()),
        )
    };
    assert!(add(para, RUN).is_err());
    assert!(add(P, body).is_err());
    assert!(add(P, &other).is_err());
    assert_eq!(file.to_bytes().unwrap(), src);
    let inserted = add(P, RUN).unwrap().file;
    assert_eq!(text(&inserted, P), "HereAx");
    assert_eq!(text(&inserted, para), "Body two");
}

#[test]
fn list_markers_keep_their_own_paragraph_resets() {
    for marker in ["listtext", "pntext"] {
        let source = format!(
            r"{{\rtf1{{{{}}{{}}\defpap \sa160}}{{{{}}}}{{{{}}}}\intbl\par {{\{marker}\pard\tab}}two\cell }}"
        );
        let file = open_bytes(source.into_bytes()).unwrap();
        let next = format!("{CELL}/p[2]");
        let changed = file
            .set(P, Props::from_wire([("spaceAfter", "12pt")]))
            .unwrap();
        assert_eq!(prop(&changed, P, "spaceAfter"), "12pt");
        assert_eq!(text(&changed, &next), "two");
        assert_eq!(
            prop(&changed, &next, "spaceAfter"),
            prop(&file, &next, "spaceAfter")
        );
        let bytes = String::from_utf8(changed.to_bytes().unwrap()).unwrap();
        assert!(bytes.contains(&format!(r"{{\{marker}\pard\tab}}")));
    }
}

#[test]
fn edits_beside_a_cell_equation_retain_its_source_and_position() {
    let src = br"{\rtf1\ansi\trowd\cellx2000\cellx4000\pard\intbl Left{\mmath{\mr x}}Right\cell Next\cell\row\pard End\par}";
    let file = open_bytes(src.as_slice()).unwrap();
    let eq = "/equation[1]";
    assert_eq!(prop(&file, eq, "mode"), "inline");
    assert_eq!(text(&file, P), "LeftRight");
    let edit = file
        .set(RUN, Props::from_wire([("text", "First")]))
        .unwrap();
    assert_eq!(text(&edit, P), "FirstRight");
    assert_eq!(text(&edit, NEXT), "Next");
    assert_eq!(prop(&edit, eq, "mode"), "inline");
    let bytes = String::from_utf8(edit.to_bytes().unwrap()).unwrap();
    assert!(bytes.contains(r"{\mmath{\mr x}}Right"));
    assert_eq!(file.to_bytes().unwrap(), src);
}

#[test]
fn a_batch_retains_only_the_first_and_last_table_snapshots() {
    use litchi_ops::{EditOptions, ItemResult, batch::Options, transaction::SemanticLimits};
    let rows = r"\trowd\cellx1440\cellx2880\pard\intbl A\cell B\cell\row ".repeat(128);
    let bytes = format!(r"{{\rtf1\ansi{rows}}}").into_bytes();
    let file = open_bytes(bytes.clone()).unwrap();
    let limits = SemanticLimits::builder()
        .max_snapshot_bytes(bytes.len() * 12)
        .unwrap()
        .build()
        .unwrap();
    let edits: Vec<_> = (1..=20)
        .map(|i| {
            let mut item = litchi_ops::BatchItem::new("set");
            item.path = Some(format!("/body/tbl[1]/tr[{i}]/tc[1]/p[1]").into());
            item.props = Some(Props::from_wire([("align", "center")]));
            item
        })
        .collect();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let options = Options::new()
            .mode(mode)
            .edit_options(EditOptions::new().semantic_limits(limits.clone()));
        let result = file.batch_with(&edits, &options).unwrap();
        assert!(
            result
                .value()
                .iter()
                .all(|item| matches!(item,ItemResult::Applied(a) if a.changed))
        );
        assert_eq!(
            result
                .patch()
                .inverse()
                .apply(result.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
    }
}
