//! Grid edits across merged cells.
use super::{Code, TABLE, fixture, open, prop, props, text};
use litchi_ops::{
    BatchItem, File, Key, Props,
    batch::{Options, Unsupported},
};

#[test]
fn covered_seeds_are_named_and_warning_mode_keeps_visible_assignments() {
    let warn = Options::new().unsupported(Unsupported::Warn);
    for (kind, anchor, span, key, other, visible) in [
        (
            "tr",
            "/slide[1]/table[1]/tr[1]/tc[2]",
            "rowspan",
            "C2",
            ("c1", "visible"),
            "/slide[1]/table[1]/tr[2]/tc[1]",
        ),
        (
            "col",
            "/slide[1]/table[1]/tr[2]/tc[1]",
            "colspan",
            "Text",
            ("width", "2cm"),
            "/slide[1]/table[1]/col[2]",
        ),
    ] {
        let file = open(&fixture(), false)
            .set(anchor, props! {Key::wire(span)=>2})
            .unwrap();
        let before = file.to_bytes().unwrap();
        let mut item = BatchItem::new("add");
        item.kind = Some(kind.into());
        item.parent = Some(TABLE.into());
        item.index = Some(1);
        item.props = Some(Props::from_wire([other, (key, "hidden")]));
        let error = file.apply(&item).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert_eq!(error.property_wire(), Some(key));
        assert!(file.to_bytes().unwrap() == before);
        let saved = file.apply_with(&item, &warn).unwrap();
        assert_eq!(saved.value().warnings.len(), 1);
        assert_eq!(saved.value().warnings[0].property_wire(), Some(key));
        let changed = saved.file();
        assert_eq!(prop(changed, anchor, span).as_deref(), Some("3"));
        assert_eq!(text(changed, "/slide[1]/table[1]/tr[2]/tc[2]"), "");
        if kind == "tr" {
            assert_eq!(text(changed, visible), other.1);
        } else {
            assert_eq!(prop(changed, visible, other.0).as_deref(), Some(other.1));
            assert_eq!(text(changed, "/slide[1]/table[1]/tr[1]/tc[2]"), "");
        }
    }
}

fn marked(attrs: [&str; 4]) -> File {
    let mut package = litchi_opc::OpcPackage::from_bytes(&fixture(), Default::default()).unwrap();
    let part = package
        .get_part_mut(&litchi_opc::PackURI::new("/ppt/slides/slide1.xml").unwrap())
        .unwrap();
    let mut xml = String::from_utf8(part.blob().to_vec()).unwrap();
    for a in attrs {
        xml = xml.replacen("<a:tc>", &format!("<a:tc {a}>"), 1);
    }
    part.set_blob(xml.into_bytes());
    let mut out = Vec::new();
    package.write_to(std::io::Cursor::new(&mut out)).unwrap();
    open(&out, false)
}

const FIRST: &str = "/slide[1]/table[1]/tr[1]/tc[1]";
const ANCHOR: &str = r#"gridSpan="2" rowSpan="2""#;
const BOTH: &str = r#"hMerge="1" vMerge="1""#;

fn insert(kind: &'static str) -> litchi_ops::NewNode<'static> {
    litchi_ops::NewNode::wire(kind).at(litchi_ops::Placement::Position(litchi_core::Position::new(
        1,
    )))
}

#[test]
fn contradictory_cells_refuse_grid_edits_without_partial_changes() {
    for data in [
        [ANCHOR, r#"hMerge="1""#, r#"vMerge="1""#, r#"hMerge="1""#],
        [
            r#"gridSpan="2""#,
            r#"hMerge="1" rowSpan="2""#,
            "",
            r#"vMerge="1""#,
        ],
        [ANCHOR, r#"hMerge="1" rowSpan="3""#, r#"vMerge="1""#, BOTH],
    ] {
        let file = marked(data);
        let before = file.to_bytes().unwrap();
        assert!(
            file.set(
                "/slide[1]/table[1]/tr[1]/tc[2]",
                Props::from_wire([("fill", "123456")])
            )
            .is_err()
        );
        for axis in ["tr", "col"] {
            let error = file.add(TABLE, insert(axis)).unwrap_err();
            assert_eq!(error.code(), Code::UnsupportedType, "{error}");
            let error = file
                .remove(format!("{TABLE}/{axis}[1]").as_str())
                .unwrap_err();
            assert_eq!(error.code(), Code::UnsupportedType, "{error}");
        }
        let error = file
            .set(FIRST, props! {Key::wire("gridSpan")=>1})
            .unwrap_err();
        assert_eq!(error.property_wire(), Some("gridSpan"));
        assert!(file.to_bytes().unwrap() == before);
    }
}

fn check_rectangle(file: &File, width: usize, height: usize) {
    for r in 1..=height {
        for c in 1..=width {
            let path = format!("{TABLE}/tr[{r}]/tc[{c}]");
            for (key, value) in [
                ("colspan", (c == 1 && width > 1).then(|| width.to_string())),
                (
                    "rowspan",
                    (r == 1 && height > 1).then(|| height.to_string()),
                ),
                ("hmerge", (c > 1).then(|| "true".into())),
                ("vmerge", (r > 1).then(|| "true".into())),
            ] {
                assert_eq!(prop(file, &path, key), value, "{path}.{key}");
            }
        }
    }
}

#[test]
fn compact_merges_promote_the_surviving_cell_with_its_own_text() {
    for [right, below] in [
        [r#"hMerge="1" rowSpan="1""#, r#"vMerge="1" gridSpan="1""#],
        [r#"hMerge="1""#, r#"vMerge="1" gridSpan="2""#],
        [BOTH, BOTH],
    ] {
        let file = marked([ANCHOR, right, below, BOTH]);
        for i in [1, 2] {
            let narrow = file.remove(format!("{TABLE}/col[{i}]").as_str()).unwrap();
            check_rectangle(&narrow, 1, 2);
            assert_eq!(text(&narrow, FIRST), if i == 1 { "b1" } else { "a1" });
            let flat = file.remove(format!("{TABLE}/tr[{i}]").as_str()).unwrap();
            check_rectangle(&flat, 2, 1);
            assert_eq!(text(&flat, FIRST), if i == 1 { "a2" } else { "a1" });
        }
    }
}

#[test]
fn compact_merges_grow_shrink_and_split() {
    let file = marked([ANCHOR, r#"hMerge="1""#, r#"vMerge="1""#, BOTH]);
    let before = file.to_bytes().unwrap();
    assert!(
        file.set(FIRST, props! {Key::wire("merge.right")=>1})
            .unwrap()
            .to_bytes()
            .unwrap()
            == before
    );
    check_rectangle(&file.add(TABLE, insert("col")).unwrap().file, 3, 2);
    check_rectangle(&file.add(TABLE, insert("tr")).unwrap().file, 2, 3);
    let small = file.set(FIRST, props! {Key::wire("rowspan")=>1}).unwrap();
    check_rectangle(&small, 2, 1);
    let full = small
        .set(FIRST, props! {Key::wire("merge.down")=>2})
        .unwrap();
    check_rectangle(&full, 2, 2);
    let split = file
        .set(
            FIRST,
            props! {Key::wire("colspan")=>1,Key::wire("rowspan")=>1},
        )
        .unwrap();
    assert_eq!(text(&split, "/slide[1]/table[1]/tr[2]/tc[2]"), "b2");
    check_rectangle(
        &split
            .set(
                FIRST,
                props! {Key::wire("rowspan")=>2,Key::wire("gridSpan")=>2},
            )
            .unwrap(),
        2,
        2,
    );
}

#[test]
fn unassigned_span_keeps_the_anchors_xml_value() {
    let file = marked([
        r#"gridSpan="2" rowSpan=" +0&#50; ""#,
        r#"hMerge="1""#,
        r#"vMerge="1""#,
        BOTH,
    ]);
    let narrow = file.set(FIRST, props! {Key::wire("gridSpan")=>1}).unwrap();
    check_rectangle(&narrow, 1, 2);
}

#[test]
fn an_unmarked_continuation_cannot_start_an_overlapping_merge() {
    for (span, path, key) in [
        (
            r#"gridSpan="2""#,
            "/slide[1]/table[1]/tr[1]/tc[2]",
            "rowSpan",
        ),
        (
            r#"rowSpan="2""#,
            "/slide[1]/table[1]/tr[2]/tc[1]",
            "gridSpan",
        ),
    ] {
        let file = marked([span, "", "", ""]);
        let before = file.to_bytes().unwrap();
        let err = file.set(path, props! {Key::wire(key)=>2}).unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedProperty);
        assert_eq!(err.property_wire(), Some(key));
        assert!(file.to_bytes().unwrap() == before);
    }
}

#[test]
fn covered_formats_follow_the_anchor_and_leave_hidden_text_alone() {
    use litchi_ops::{BatchMode, ItemResult};
    let first = "/slide[1]/table[1]/tr[1]/tc[1]";
    let last = "/slide[1]/table[1]/tr[2]/tc[2]";
    let set = |path: &'static str, fill: &'static str| {
        let mut item = BatchItem::new("set");
        item.path = Some(path.into());
        item.props = Some(Props::from_wire([("fill", fill)]));
        item
    };
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let file = open(&fixture(), mode == BatchMode::Atomic)
            .set(last, Props::from_wire([("fill", "0000FF")]))
            .unwrap()
            .set(
                first,
                Props::from_wire([("fill", "FF0000"), ("colspan", "2"), ("rowspan", "2")]),
            )
            .unwrap();
        let bytes = file.to_bytes().unwrap();
        assert_eq!(prop(&file, first, "fill"), prop(&file, last, "fill"));
        assert!(
            file.apply(set(last, "FF0000"))
                .unwrap()
                .file()
                .to_bytes()
                .unwrap()
                == bytes
        );
        let blue = file.apply(set(last, "0000FF")).unwrap();
        assert_eq!(prop(blue.file(), first, "fill").as_deref(), Some("#0000FF"));
        assert!(
            blue.patch()
                .inverse()
                .apply(blue.file())
                .unwrap()
                .to_bytes()
                .unwrap()
                == bytes
        );
        for (a, b) in [(first, last), (last, first)] {
            let repeated = file
                .batch([set(a, "0000FF"), set(b, "0000FF")], mode)
                .unwrap();
            assert_eq!(repeated.diagnostics().commits(), 1);
            assert!(repeated.file().to_bytes().unwrap() == blue.file().to_bytes().unwrap());
            assert!(
                matches!(repeated.value(), [ItemResult::Applied(first), ItemResult::Applied(second)] if first.changed && !second.changed)
            );
            let batch = file
                .batch([set(a, "0000FF"), set(b, "FF0000")], mode)
                .unwrap();
            assert_eq!(
                prop(batch.file(), first, "fill"),
                prop(&file, first, "fill")
            );
            assert_eq!(text(batch.file(), last), "b2");
        }
        let mut mixed = set(last, "00FF00");
        mixed.props = Some(Props::from_wire([("TeXt", "hidden"), ("fill", "00FF00")]));
        let result = file
            .batch_with(
                [mixed],
                &Options::new().mode(mode).unsupported(Unsupported::Warn),
            )
            .unwrap();
        let ItemResult::Applied(applied) = &result.value()[0] else {
            panic!("format should apply")
        };
        assert_eq!(applied.warnings[0].property_wire(), Some("TeXt"));
        assert_ne!(
            prop(result.file(), first, "fill"),
            prop(&file, first, "fill")
        );
        assert_eq!(
            prop(result.file(), last, "fill"),
            prop(result.file(), first, "fill")
        );
        let split = result
            .file()
            .set(
                first,
                Props::from_wire([("colspan", "1"), ("rowspan", "1")]),
            )
            .unwrap();
        assert_eq!(prop(&split, last, "fill").as_deref(), Some("#0000FF"));
    }
}

#[test]
fn split_from_a_covered_cell_preserves_every_cells_text() {
    use litchi_ops::BatchMode;
    let corner = "/slide[1]/table[1]/tr[2]/tc[2]";
    let source = marked([ANCHOR, r#"hMerge="1""#, r#"vMerge="1""#, BOTH]);
    let original = source.to_bytes().unwrap();
    for keys in [
        [("colspan", "1"), ("rowspan", "1")],
        [("rowspan", "1"), ("colspan", "1")],
    ] {
        let mut item = BatchItem::new("set");
        item.path = Some(corner.into());
        item.props = Some(Props::from_wire(keys));
        let split = source.apply(&item).unwrap();
        let bytes = split.file().to_bytes().unwrap();
        assert_eq!(text(split.file(), FIRST), "a1");
        assert_eq!(text(split.file(), corner), "b2");
        assert_eq!(prop(split.file(), FIRST, "rowspan"), None);
        assert_eq!(prop(split.file(), FIRST, "colspan"), None);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let batch = source.batch([item.clone(), item.clone()], mode).unwrap();
            assert!(batch.file().to_bytes().unwrap() == bytes);
            assert!(
                batch
                    .patch()
                    .inverse()
                    .apply(batch.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == original
            );
        }
    }
}

#[test]
fn moving_a_line_keeps_the_other_axis_merged_and_can_cross_a_whole_merge() {
    use litchi_ops::{BatchMode, NewNode, Placement};
    for (axis, span, next, value) in [
        ("tr", "colspan", "/slide[1]/table[1]/tr[2]/tc[1]", "a2"),
        ("col", "rowspan", "/slide[1]/table[1]/tr[1]/tc[2]", "b1"),
    ] {
        let source = open(&fixture(), false)
            .set(FIRST, props! {Key::wire(span)=>2})
            .unwrap();
        let path = format!("{TABLE}/{axis}[1]");
        let moved = source.move_to(&path, Placement::End).unwrap();
        assert_eq!(text(&moved, FIRST), value);
        assert_eq!(text(&moved, next), "a1");
        assert_eq!(prop(&moved, next, span).as_deref(), Some("2"));

        let table = source
            .set(
                FIRST,
                props! {Key::wire("rowspan")=>2,Key::wire("colspan")=>2},
            )
            .unwrap()
            .add(TABLE, NewNode::wire(axis))
            .unwrap()
            .file;
        let bytes = table.to_bytes().unwrap();
        let path3 = format!("{TABLE}/{axis}[3]");
        for eager in [false, true] {
            let file = open(&bytes, eager);
            for target in [&path, &path3] {
                assert!(
                    file.move_to(target, 1usize)
                        .unwrap_err()
                        .to_string()
                        .contains("Split")
                );
            }
            let mut item = BatchItem::new("move");
            item.path = Some(path3.clone().into());
            item.before = Some(path.clone().into());
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let change = file.batch([item.clone()], mode).unwrap();
                let result = open(&change.file().to_bytes().unwrap(), eager);
                assert_eq!(text(&result, next), "a1");
                assert_eq!(prop(&result, next, span).as_deref(), Some("2"));
                assert!(
                    change
                        .patch()
                        .inverse()
                        .apply(change.file())
                        .unwrap()
                        .to_bytes()
                        .unwrap()
                        == bytes
                );
            }
        }
    }
}
