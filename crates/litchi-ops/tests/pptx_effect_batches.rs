//! Many edits of 3-D effects, glyph paint and pictures in one PPTX batch.
#![cfg(feature = "pptx")]

use litchi_ops::batch::{Options, Unsupported};
use litchi_ops::{BatchItem, BatchMode, Code, File, ItemResult, NewNode, Props, create};

const PNG: &str = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==";

type Pairs = [(&'static str, &'static str)];

/// The new keys, each with a second value.
const EDITS: [(&Pairs, &Pairs); 7] = [
    (
        &[("bevel", "circle-5"), ("lighting", "threePt")],
        &[("bevel", "slope-3"), ("lighting", "soft")],
    ),
    (
        &[("depth", "12"), ("material", "metal")],
        &[("depth", "4"), ("material", "matte")],
    ),
    (&[("textFill", "FF0000-0000FF-45")], &[("textFill", "none")]),
    (
        &[("textOutline", "1pt:FF0000")],
        &[("textOutline", "2pt:00FF00")],
    ),
    (&[("superscript", "true")], &[("subscript", "true")]),
    (&[("textWarp", "wave1")], &[("textWarp", "archUp")]),
    (&[("image", PNG)], &[("fill", "00FF00")]),
];

fn deck(shapes: usize) -> File {
    let mut file = create(litchi_core::FileFormat::Pptx).unwrap();
    if file.query("slide").unwrap().count() == 0 {
        file = file.add("/", NewNode::wire("slide")).unwrap().file;
    }
    let items: Vec<BatchItem<'_>> = (0..shapes)
        .map(|_| {
            let mut item = BatchItem::new("add");
            item.parent = Some("/slide[1]".into());
            item.kind = Some("shape".into());
            item.props = Some(Props::from_wire([
                ("text", "words"),
                ("width", "2cm"),
                ("height", "1cm"),
            ]));
            item
        })
        .collect();
    let commit = file.batch(&items, BatchMode::Atomic).unwrap();
    commit.file().clone()
}

fn item(shape: usize, props: &Pairs) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(format!("/slide[1]/shape[{shape}]").into());
    item.props = Some(Props::from_wire(props.iter().copied()));
    item
}

#[test]
fn a_long_batch_of_each_effect_succeeds() {
    let file = deck(1000);
    for (props, _) in EDITS {
        let items: Vec<_> = (1..=1000).map(|shape| item(shape, props)).collect();
        let commit = file.batch(&items, BatchMode::Atomic).unwrap();
        assert_eq!(commit.value().len(), 1000);
        assert!(
            commit
                .value()
                .iter()
                .all(|result| matches!(result, ItemResult::Applied(applied) if applied.changed)),
            "{props:?}"
        );
    }
}

#[test]
fn a_long_batch_of_cell_effects_succeeds() {
    let mut table = BatchItem::new("add");
    table.parent = Some("/slide[1]".into());
    table.kind = Some("table".into());
    table.props = Some(Props::from_wire([("rows", "40"), ("cols", "25")]));
    let file = deck(1)
        .batch(&[table], BatchMode::Atomic)
        .unwrap()
        .file()
        .clone();
    let edits: [&Pairs; 3] = [
        &[("bevel", "circle-5")],
        &[("fill", "FF0000"), ("opacity", "0.5")],
        &[("image", PNG)],
    ];
    for props in edits {
        let items: Vec<_> = (0..1000)
            .map(|cell| {
                let mut item = item(1, props);
                let (row, column) = (cell / 25 + 1, cell % 25 + 1);
                item.path = Some(format!("/slide[1]/table[1]/tr[{row}]/tc[{column}]").into());
                item
            })
            .collect();
        let commit = file.batch(&items, BatchMode::Atomic).unwrap();
        assert_eq!(commit.value().len(), 1000);
        let single = file.batch(&items[..1], BatchMode::Atomic).unwrap();
        let two = file.batch(&items[..2], BatchMode::Atomic).unwrap();
        let next = single
            .file()
            .batch(&items[1..2], BatchMode::Atomic)
            .unwrap();
        assert!(two.file().to_bytes().unwrap() == next.file().to_bytes().unwrap());
    }
}

#[test]
fn a_batch_equals_its_items_one_at_a_time() {
    let file = deck(3);
    for (first, second) in EDITS {
        let items = [item(1, first), item(2, second), item(3, first)];
        let commit = file.batch(&items, BatchMode::Atomic).unwrap();
        let mut single = file.clone();
        for item in &items {
            single = single
                .batch([item], BatchMode::Atomic)
                .unwrap()
                .file()
                .clone();
        }
        assert!(
            commit.file().to_bytes().unwrap() == single.to_bytes().unwrap(),
            "{first:?}"
        );
        let back = commit.patch().inverse().apply(commit.file()).unwrap();
        assert!(back.to_bytes().unwrap() == file.to_bytes().unwrap());

        // There and back again in one batch.
        let base = file
            .batch([&items[0]], BatchMode::Atomic)
            .unwrap()
            .file()
            .clone();
        let there = [item(1, second), item(1, first)];
        let commit = base.batch(&there, BatchMode::Atomic).unwrap();
        let node = commit.file().get("/slide[1]/shape[1]").unwrap();
        let before = base.get("/slide[1]/shape[1]").unwrap();
        let read = |node: &litchi_ops::node::Node<'_>| {
            node.view()
                .format()
                .unwrap()
                .map(|p| format!("{}={p}", p.key()))
                .collect::<Vec<_>>()
        };
        assert_eq!(read(&node), read(&before), "{first:?}");
    }
}

#[test]
fn a_refused_effect_names_its_item_and_can_be_skipped() {
    let file = deck(4);
    let items = [
        item(1, &[("bevel", "circle")]),
        item(2, &[("superscript", "true")]),
        item(3, &[("fillRect", "10,0,0,0"), ("depth", "3")]),
        item(4, &[("textFill", "none")]),
    ];
    let error = file.batch(&items, BatchMode::Atomic).unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some("fillRect"));
    assert_eq!(error.item(), Some(2));
    let warn = Options::new().unsupported(Unsupported::Warn);
    let commit = file.batch_with(&items, &warn).unwrap();
    let ItemResult::Applied(applied) = &commit.value()[2] else {
        panic!("the depth is supported");
    };
    assert_eq!(applied.warnings[0].property_wire(), Some("fillRect"));
    let node = commit.file().get("/slide[1]/shape[3]").unwrap();
    let mut format = node.view().format().unwrap();
    assert!(format.any(|p| p.key() == "depth"));
}
