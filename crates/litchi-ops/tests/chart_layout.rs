//! Manual layout on ordinary DrawingML charts.
#![cfg(feature = "xlsx")]

use litchi_core::FileFormat;
use litchi_ops::{BatchItem, BatchMode, Code, File, Key, NewNode, Props, create, open_bytes};

const PATH: &str = "/Sheet1/chart[1]";
const LAYOUT: [(&str, &str); 10] = [
    ("plotArea.x", "0.12"),
    ("plotArea.y", "0.18"),
    ("plotArea.w", "0.75"),
    ("plotArea.h", "0.6"),
    ("title.x", "0.25"),
    ("title.y", "0.02"),
    ("legend.x", "0.15"),
    ("legend.y", "0.82"),
    ("legend.w", "0.7"),
    ("legend.h", "0.1"),
];

fn chart() -> NewNode<'static> {
    NewNode::wire("chart")
        .prop(Key::wire("data"), "Sales:1,2,3;Plan:5,2,1")
        .prop(Key::wire("title"), "Sales")
}
fn set(props: Props<'static>) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(PATH.into());
    item.props = Some(props);
    item
}
fn check(file: &File) {
    let node = file.get(PATH).unwrap();
    for (key, expected) in LAYOUT {
        let value = node
            .view()
            .format()
            .unwrap()
            .find(|p| p.key() == key)
            .unwrap_or_else(|| panic!("missing {key}"))
            .value()
            .to_string();
        assert_eq!(value, expected, "{key}");
    }
}

#[test]
fn layout_edits_preserve_the_chart_and_replay() {
    let blank = create(FileFormat::Xlsx).unwrap();
    let node = chart().with_props(Props::from_wire(LAYOUT)).unwrap();
    let bytes = blank.add("/Sheet1", node).unwrap().file.to_bytes().unwrap();
    let file = open_bytes(bytes.clone()).unwrap();
    check(&file);
    assert_eq!(file.query("chart[plotArea.x=0.12]").unwrap().count(), 1);
    let same = set(Props::from_wire(LAYOUT));
    let combined = set(Props::from_wire([("plotLayout", "0.12,0.18,0.75,0.6")]));
    for edit in [&same, &combined] {
        assert_eq!(file.apply(edit).unwrap().file().to_bytes().unwrap(), bytes);
    }
    let other = set(Props::from_wire(
        LAYOUT.iter().rev().map(|&(k, _)| (k, "0.3")),
    ));
    let changed = file.apply(&other).unwrap();
    assert!(changed.value().changed);
    assert_eq!(
        changed
            .patch()
            .inverse()
            .apply(changed.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        bytes
    );
    let dump = file.dump().unwrap();
    assert!(dump.warnings().is_empty(), "{:?}", dump.warnings());
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        check(file.batch([&other, &same], mode).unwrap().file());
        check(blank.batch(dump.items(), mode).unwrap().file());
    }
    assert_eq!(
        file.remove(PATH).unwrap().query("chart").unwrap().count(),
        0
    );
}

#[test]
fn reject_duplicate_and_invalid_layout_properties() {
    let file = create(FileFormat::Xlsx)
        .unwrap()
        .add("/Sheet1", chart())
        .unwrap()
        .file;
    for fields in [
        [("plotLayout", "0,0,1,1"), ("plotArea.x", "0")],
        [("title.x", "0"), ("Title.X", "0.1")],
    ] {
        for props in [fields, [fields[1], fields[0]]] {
            assert_eq!(
                file.apply(set(Props::from_wire(props))).unwrap_err().code(),
                Code::InvalidArgument
            );
        }
    }
    for (key, value) in [
        ("plotLayout", "0,0,1"),
        ("plotLayout", "0,0,1,1,1"),
        ("title.x", "1.1"),
        ("legend.y", "-1"),
    ] {
        assert_eq!(
            file.apply(set(Props::from_wire([(key, value)])))
                .unwrap_err()
                .code(),
            Code::InvalidValue
        );
    }
}

#[test]
fn plot_coordinates_require_the_corresponding_dimension() {
    let blank = create(FileFormat::Xlsx).unwrap();
    for (position, size) in [("plotArea.x", "plotArea.w"), ("plotArea.y", "plotArea.h")] {
        let added = blank.add("/Sheet1", chart()).unwrap();
        let update = set(Props::from_wire([(position, "0.12"), ("title", "New")]));
        let err = added.file.apply(&update).unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedProperty);
        assert_eq!(err.property_wire(), Some(position));
        for props in [
            [(position, "0.12"), (size, "0.75")],
            [(size, "0.75"), (position, "0.12")],
        ] {
            let changed = added.file.apply(set(Props::from_wire(props))).unwrap();
            assert!(
                !changed
                    .file()
                    .apply(set(Props::from_wire([(position, "0.12")])))
                    .unwrap()
                    .value()
                    .changed
            );
            assert!(
                changed
                    .file()
                    .apply(set(Props::from_wire([(position, "0.15")])))
                    .unwrap()
                    .value()
                    .changed
            );
        }
    }
}

#[cfg(all(feature = "docx", feature = "pptx", feature = "xlsb"))]
#[test]
fn shared_hosts_keep_manual_layout_during_data_edits() {
    for (fmt, parent) in [
        (FileFormat::Docx, "/body/p[1]"),
        (FileFormat::Pptx, "/slide[1]"),
        (FileFormat::Xlsb, "/Sheet1"),
        (FileFormat::Xlsx, "/Sheet1"),
    ] {
        let mut file = create(fmt).unwrap();
        if fmt == FileFormat::Docx {
            file = file
                .add(
                    "/body",
                    NewNode::wire("paragraph").prop(Key::wire("text"), "Test"),
                )
                .unwrap()
                .file;
        }
        if fmt == FileFormat::Pptx {
            file = file
                .add(
                    "/",
                    NewNode::wire("slide").prop(Key::wire("layout"), "Blank"),
                )
                .unwrap()
                .file;
        }
        let node = chart().with_props(Props::from_wire(LAYOUT)).unwrap();
        let added = file.add(parent, node).unwrap();
        let path = added.path.to_string();
        let mut edit = set(Props::from_wire([
            ("data", "Sales:5,9,2;Plan:7,8,1"),
            ("plotArea.y", "0.15"),
        ]));
        edit.path = Some(path.clone().into());
        let changed = added.file.apply(&edit).unwrap();
        let bytes = changed.file().to_bytes().unwrap();
        let reopened = open_bytes(bytes.clone()).unwrap();
        let props = Props::from_wire([
            ("plotLayout", "0.12,0.15,0.75,0.6"),
            ("title.x", "0.25"),
            ("legend.h", "0.1"),
        ]);
        assert_eq!(
            reopened.set(&path, props).unwrap().to_bytes().unwrap(),
            bytes
        );
        if fmt == FileFormat::Xlsb {
            let dump = added.file.dump().unwrap();
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                check(file.batch(dump.items(), mode).unwrap().file());
            }
        }
    }
}

#[test]
fn replay_keeps_the_secondary_axis_and_exact_alpha_on_manual_plots() {
    let blank = create(FileFormat::Xlsx).unwrap();
    for (kind, data, colors, setting) in [
        (
            "combo",
            "Plan:2,3;Actual:1,4",
            "4472C4,ED7D31",
            ("secondaryAxis", "2"),
        ),
        ("radar", "Team:1,2,3,4", "4472C4", ("transparency", "30")),
    ] {
        let node = NewNode::wire("chart")
            .with_props(Props::from_wire([
                ("chartType", kind),
                ("data", data),
                ("plotLayout", "0.1,0.1,0.8,0.8"),
                ("colors", colors),
                setting,
            ]))
            .unwrap();
        let file = blank.add("/Sheet1", node).unwrap().file;
        let dump = file.dump().unwrap();
        let last = dump.items().last().unwrap();
        assert_eq!(last.kind.as_deref(), Some("chart"), "{kind}");
        assert_eq!(
            last.props
                .as_ref()
                .unwrap()
                .get(Key::wire(setting.0))
                .unwrap()
                .as_text(),
            Some(setting.1)
        );
    }
}
