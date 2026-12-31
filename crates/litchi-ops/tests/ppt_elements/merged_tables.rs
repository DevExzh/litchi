//! Row and column edits through an existing rectangular merge.
use super::{Code, File, NewNode, each_owner, fixture, prop, props, reopen, text};
use litchi_core::FileFormat;
use litchi_ops::{
    BatchItem, BatchMode, ItemResult, Key, Props,
    batch::{Options, Unsupported},
};

const TABLE: &str = "/slide[1]/table[1]";
const FIRST: &str = "/slide[1]/table[1]/tr[1]/tc[1]";
const MODES: [BatchMode; 2] = [BatchMode::Atomic, BatchMode::BestEffort];

fn merged(file: &File) -> File {
    let mut out = file
        .set(FIRST, props! {Key::wire("text") => "Head"})
        .unwrap();
    for (r, c) in [(1, 2), (2, 1), (2, 2)] {
        out = out
            .set(
                format!("{TABLE}/tr[{r}]/tc[{c}]").as_str(),
                props! {Key::wire("text")=>""},
            )
            .unwrap();
    }
    out.set(
        FIRST,
        props! {Key::wire("rowspan")=>2,Key::wire("colspan")=>2},
    )
    .unwrap()
}

fn insert(kind: &'static str) -> BatchItem<'static> {
    let mut item = BatchItem::new("add");
    item.parent = Some(TABLE.into());
    item.kind = Some(kind.into());
    item.index = Some(1);
    item
}

#[test]
fn crossing_a_rectangle_keeps_one_anchor_and_round_trips() {
    let new = litchi_ops::create(FileFormat::Ppt)
        .unwrap()
        .add("/", NewNode::wire("slide"))
        .unwrap()
        .file
        .add(
            "/slide[1]",
            NewNode::wire("table").prop(Key::wire("data"), "A,B,C;D,E,F;G,H,I"),
        )
        .unwrap()
        .file;
    for bytes in [
        new.to_bytes().unwrap(),
        fixture("ole/ppt/table-options.ppt"),
    ] {
        let source = merged(&super::eager(&bytes)).to_bytes().unwrap();
        each_owner(&source, |file| {
            let last = text(&file, "/slide[1]/table[1]/tr[3]/tc[3]");
            for (kind, key) in [("tr", "rowspan"), ("col", "colspan")] {
                let add = insert(kind);
                let added = file.apply(&add).unwrap();
                let wide = reopen(added.file());
                assert_eq!(prop(&wide, FIRST, key).as_deref(), Some("3"));
                assert_eq!(text(&wide, FIRST), "Head");
                assert_eq!(
                    added
                        .patch()
                        .inverse()
                        .apply(&wide)
                        .unwrap()
                        .to_bytes()
                        .unwrap(),
                    source
                );
                for index in [1, 2] {
                    let path = format!("{TABLE}/{kind}[{index}]");
                    let smaller = reopen(&file.remove(path.as_str()).unwrap());
                    assert_eq!(text(&smaller, FIRST), if index == 1 { "" } else { "Head" });
                    assert_eq!(
                        prop(
                            &smaller,
                            FIRST,
                            if kind == "tr" { "colspan" } else { "rowspan" }
                        )
                        .as_deref(),
                        Some("2")
                    );
                }
            }
            for mode in MODES {
                let changes = [insert("tr"), insert("col")];
                let saved = file.batch(&changes, mode).unwrap();
                let extended = reopen(saved.file());
                let dump = extended.dump().unwrap();
                let replay = litchi_ops::create(FileFormat::Ppt)
                    .unwrap()
                    .batch(dump.items(), mode)
                    .unwrap();
                assert!(
                    replay
                        .value()
                        .iter()
                        .all(|r| matches!(r, ItemResult::Applied(_)))
                );
                for deck in [&extended, replay.file()] {
                    assert_eq!(text(deck, FIRST), "Head");
                    assert_eq!(text(deck, "/slide[1]/table[1]/tr[4]/tc[4]"), last);
                    for key in ["rowspan", "colspan"] {
                        assert_eq!(prop(deck, FIRST, key).as_deref(), Some("3"));
                    }
                }
                let removals = ["tr", "col"].map(|kind| {
                    let mut remove = BatchItem::new("remove");
                    remove.path = Some(format!("{TABLE}/{kind}[2]").into());
                    remove
                });
                let undone = extended.batch(&removals, mode).unwrap();
                let restored = reopen(undone.file());
                assert_eq!(text(&restored, FIRST), "Head");
                for key in ["rowspan", "colspan"] {
                    assert_eq!(prop(&restored, FIRST, key).as_deref(), Some("2"));
                }
                assert_eq!(
                    undone
                        .patch()
                        .inverse()
                        .apply(&restored)
                        .unwrap()
                        .to_bytes()
                        .unwrap(),
                    extended.to_bytes().unwrap()
                );
                assert_eq!(
                    saved
                        .patch()
                        .inverse()
                        .apply(&extended)
                        .unwrap()
                        .to_bytes()
                        .unwrap(),
                    source
                );
            }
        });
    }
}

#[test]
fn covered_seeds_name_the_caller_and_leave_other_properties_editable() {
    let file = merged(&super::eager(&fixture("ole/ppt/table-options.ppt")));
    for (kind, bad, good) in [
        ("tr", ("C2", "hidden"), ("c3", "shown")),
        ("col", ("Text", "hidden"), ("width", "1in")),
    ] {
        for props in [[bad, good], [good, bad]] {
            let mut item = insert(kind);
            item.props = Some(Props::from_wire(props));
            let err = file.apply(&item).unwrap_err();
            assert_eq!(err.code(), Code::UnsupportedProperty);
            assert_eq!(err.property_wire(), Some(bad.0));
            for mode in MODES {
                let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
                let saved = file.batch_with([&item], &options).unwrap();
                let [ItemResult::Applied(applied)] = saved.value() else {
                    panic!("a visible assignment must apply")
                };
                assert_eq!(applied.warnings.len(), 1);
                assert_eq!(applied.warnings[0].property_wire(), Some(bad.0));
                let after = reopen(saved.file());
                assert_eq!(text(&after, FIRST), "Head");
                if kind == "tr" {
                    assert_eq!(text(&after, "/slide[1]/table[1]/tr[2]/tc[3]"), "shown");
                } else {
                    assert_eq!(
                        prop(&after, "/slide[1]/table[1]/col[2]", "width").as_deref(),
                        Some("2.54cm")
                    );
                    assert_eq!(text(&after, "/slide[1]/table[1]/tr[3]/tc[2]"), "");
                }
            }
        }
    }
}

#[test]
fn powerpoint_bands_share_the_display_grid_and_restore_exactly() {
    let source = fixture("microsoft-office/powerpoint/powerpoint-text-table.ppt");
    let table = "/slide[3]/table[1]";
    each_owner(&source, |file| {
        for (kind, key, count) in [("tr", "rows", 4), ("col", "columns", 3)] {
            for command in ["add", "remove"] {
                let mut op = BatchItem::new(command);
                let delta = if command == "add" {
                    op.parent = Some(table.into());
                    op.kind = Some(kind.into());
                    op.index = Some(1);
                    1
                } else {
                    op.path = Some(format!("{table}/{kind}[2]").into());
                    -1
                };
                let changed = file.apply(&op).unwrap();
                let deck = reopen(changed.file());
                assert_eq!(prop(&deck, table, key), Some((count + delta).to_string()));
                assert_eq!(text(&deck, "/slide[3]/table[1]/tr[1]/tc[1]"), "Item");
                assert_eq!(
                    changed
                        .patch()
                        .inverse()
                        .apply(&deck)
                        .unwrap()
                        .to_bytes()
                        .unwrap(),
                    source
                );
                for mode in MODES {
                    let saved = file.batch_with([&op], &Options::new().mode(mode)).unwrap();
                    assert_eq!(saved.file().to_bytes().unwrap(), deck.to_bytes().unwrap());
                    assert_eq!(
                        saved
                            .patch()
                            .inverse()
                            .apply(&deck)
                            .unwrap()
                            .to_bytes()
                            .unwrap(),
                        source
                    );
                }
            }
        }
    })
}

#[test]
fn merge_split_and_size_on_native_and_imported_tables() {
    let new = litchi_ops::create(FileFormat::Ppt)
        .unwrap()
        .add("/", NewNode::wire("slide"))
        .unwrap()
        .file
        .add(
            "/slide[1]",
            NewNode::wire("table").prop(Key::wire("data"), "Item,Quantity,Total;Apples,3,4;X,Y,Z"),
        )
        .unwrap()
        .file;
    for (file, slide) in [
        (new, 1),
        (
            super::eager(&fixture(
                "microsoft-office/powerpoint/powerpoint-text-table.ppt",
            )),
            3,
        ),
    ] {
        let table = format!("/slide[{slide}]/table[1]");
        let first = format!("{table}/tr[1]/tc[1]");
        let sized = file
            .set(
                format!("{table}/tr[2]").as_str(),
                props! {Key::wire("height")=>"54pt"},
            )
            .unwrap()
            .set(
                format!("{table}/col[2]").as_str(),
                props! {Key::wire("width")=>"120pt"},
            )
            .unwrap();
        let read = reopen(&sized);
        for (target, key, size) in [("tr", "height", "54pt"), ("col", "width", "120pt")] {
            let path = format!("{table}/{target}[2]");
            assert_eq!(prop(&read, &path, key).as_deref(), Some(size));
            let same = read
                .set(path.as_str(), props! {Key::wire(key)=>size})
                .unwrap();
            assert_eq!(same.to_bytes().unwrap(), read.to_bytes().unwrap());
        }
        let merged = read
            .set(
                first.as_str(),
                props! {Key::wire("rowspan")=>2,Key::wire("colspan")=>2},
            )
            .unwrap();
        let view = reopen(&merged);
        assert_eq!(
            text(&view, &first).replace('\r', "\n"),
            "Item\nQuantity\nApples\n3"
        );
        let split = view
            .set(
                first.as_str(),
                props! {Key::wire("colspan")=>1,Key::wire("rowspan")=>1},
            )
            .unwrap();
        let out = reopen(&split);
        assert_eq!(text(&out, &first), text(&view, &first));
        assert_eq!(text(&out, &format!("{table}/tr[2]/tc[2]")), "");
        assert_eq!(
            text(&out, &format!("{table}/tr[2]/tc[3]")),
            text(&file, &format!("{table}/tr[2]/tc[3]"))
        );
    }
}

#[test]
fn insertion_carries_the_neighbors_span_and_validates_covered_seeds() {
    let mut file = litchi_ops::create(FileFormat::Ppt)
        .unwrap()
        .add("/", NewNode::wire("slide"))
        .unwrap()
        .file
        .add(
            "/slide[1]",
            NewNode::wire("table").prop(Key::wire("data"), "A,,C,D;,,G,;I,J,K,L;M,,O,P"),
        )
        .unwrap()
        .file;
    for (r, c, h, w) in [(1, 1, 2, 2), (2, 3, 1, 2), (3, 2, 2, 1)] {
        file = file
            .set(
                format!("{TABLE}/tr[{r}]/tc[{c}]").as_str(),
                props! {Key::wire("rowspan")=>h, Key::wire("colspan")=>w},
            )
            .unwrap();
    }
    let mut add = insert("tr");
    let col = insert("col");
    let wide = file.apply(&col).unwrap();
    assert_eq!(
        prop(wide.file(), "/slide[1]/table[1]/tr[3]/tc[2]", "rowspan").as_deref(),
        Some("2")
    );
    for args in [
        [("C4", "hidden"), ("c3", "shown")],
        [("c3", "shown"), ("C4", "hidden")],
    ] {
        add.props = Some(Props::from_wire(args));
        let err = file.apply(&add).unwrap_err();
        assert_eq!(err.property_wire(), Some("C4"));
        for mode in MODES {
            let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
            let saved = file.batch_with([&add], &options).unwrap();
            let [ItemResult::Applied(done)] = saved.value() else {
                panic!("missing row")
            };
            assert_eq!(done.warnings[0].property_wire(), Some("C4"));
            let cell = "/slide[1]/table[1]/tr[2]/tc[3]";
            let deck = reopen(saved.file());
            assert_eq!(text(&deck, cell), "shown");
            assert_eq!(prop(&deck, cell, "colspan").as_deref(), Some("2"));
            assert_eq!(text(&deck, "/slide[1]/table[1]/tr[3]/tc[3]"), "G");
            assert_eq!(
                saved
                    .patch()
                    .inverse()
                    .apply(&deck)
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                file.to_bytes().unwrap()
            );
        }
    }
}

#[test]
fn fully_hidden_edges_survive_text_edits_and_replay() {
    let deck = litchi_ops::create(FileFormat::Ppt)
        .unwrap()
        .add("/", NewNode::wire("slide"))
        .unwrap()
        .file
        .add(
            "/slide[1]",
            NewNode::wire("table")
                .prop(Key::wire("data"), "One,Two;Three,Four")
                .prop(Key::wire("colWidths"), "80pt,120pt"),
        )
        .unwrap()
        .file;
    let joined = deck
        .set(
            FIRST,
            props! {Key::wire("rowspan")=>2,Key::wire("colspan")=>2},
        )
        .unwrap();
    let moved = joined
        .set(
            TABLE,
            props! {Key::wire("name")=>"Totals",Key::wire("x")=>"34pt",Key::wire("width")=>"180pt"},
        )
        .unwrap();
    let moved = reopen(&moved);
    assert_eq!(prop(&moved, TABLE, "name").as_deref(), Some("Totals"));
    assert_eq!(prop(&moved, TABLE, "width").as_deref(), Some("6.35cm"));
    assert_eq!(prop(&moved, FIRST, "colspan").as_deref(), Some("2"));
    let mut borders = BatchItem::new("set");
    borders.path = Some(TABLE.into());
    borders.props = Some(Props::from_wire([
        ("Border.Top", "2pt solid 990000"),
        ("rowHeight", "52pt"),
    ]));
    for mode in MODES {
        let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
        let saved = joined.batch_with([&borders], &options).unwrap();
        let [ItemResult::Applied(done)] = saved.value() else {
            panic!("resize failed")
        };
        assert_eq!(done.warnings[0].property_wire(), Some("Border.Top"));
        assert_eq!(
            prop(saved.file(), "/slide[1]/table[1]/tr[2]", "height").as_deref(),
            Some("52pt")
        );
    }
    for (key, value) in [("FiLL", "#990000"), ("BoLD", "true")] {
        let mut item = BatchItem::new("set");
        item.path = Some(FIRST.into());
        item.props = Some(Props::from_wire([(key, value), ("text", "A & B")]));
        assert_eq!(joined.apply(&item).unwrap_err().property_wire(), Some(key));
        for mode in MODES {
            let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
            let result = joined.batch_with([&item], &options).unwrap();
            let [ItemResult::Applied(done)] = result.value() else {
                panic!("text edit failed")
            };
            assert_eq!(done.warnings[0].property_wire(), Some(key));
            let view = reopen(result.file());
            assert_eq!(text(&view, FIRST), "A & B");
            assert_eq!(prop(&view, FIRST, "colspan").as_deref(), Some("2"));
        }
    }
    let edited = reopen(&joined)
        .set(FIRST, props! {Key::wire("text")=>"A & B"})
        .unwrap();
    let dump = reopen(&edited).dump().unwrap();
    for mode in MODES {
        let replay = litchi_ops::create(FileFormat::Ppt)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        for file in [&edited, replay.file()] {
            let view = reopen(file);
            assert_eq!(text(&view, FIRST), "A & B");
            assert_eq!(prop(&view, FIRST, "rowspan").as_deref(), Some("2"));
            assert_eq!(prop(&view, FIRST, "colspan").as_deref(), Some("2"));
            assert_eq!(
                prop(&view, "/slide[1]/table[1]/col[2]", "width").as_deref(),
                Some("120pt")
            );
        }
    }
}

#[test]
fn skipped_spans_preserve_the_input_spelling_and_apply_text() {
    let file = super::eager(&fixture("ole/ppt/table-options.ppt"));
    let span = ("ColSpan", "2");
    let text_edit = ("text", "Updated");
    for keys in [[span, text_edit], [text_edit, span]] {
        let mut item = BatchItem::new("set");
        item.path = Some(FIRST.into());
        item.props = Some(Props::from_wire(keys));
        for mode in MODES {
            let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
            let result = file.batch_with([&item], &options).unwrap();
            let [ItemResult::Applied(done)] = result.value() else {
                panic!("cell edit failed")
            };
            assert_eq!(done.warnings[0].property_wire(), Some(span.0));
            assert_eq!(text(result.file(), FIRST), "Updated");
            assert!(prop(result.file(), FIRST, "colspan").is_none());
        }
    }
}
