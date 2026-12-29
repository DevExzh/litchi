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
    let auto = set(Props::from_wire([
        ("titleLayout", "none"),
        ("legend.x", "auto"),
        ("plotLayout", "auto"),
    ]));
    assert!(!file.apply(auto).unwrap().value().changed);
    for fields in [
        [("plotLayout", "0,0,1,1"), ("plotArea.x", "0")],
        [("legend.x", "none"), ("legendLayout", "auto")],
        [("titleLayout", "auto"), ("title.y", "0.15")],
        [("plotArea.w", "auto"), ("plotLayout", "0,0,1,1")],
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
        ("plotLayout", "none,garbage"),
        ("titleLayout", "auto,garbage"),
        ("legendLayout", "none,0,1,1"),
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
        let original = added.file.to_bytes().unwrap();
        let before = open_bytes(original.clone()).unwrap();
        for changes in [
            [
                ("titleLayout", "auto"),
                ("legendLayout", "none"),
                ("plotLayout", "auto"),
            ],
            [
                ("title.x", "none"),
                ("legend", "top"),
                ("plotArea.x", "auto"),
            ],
        ] {
            let mut clear = set(Props::from_wire(changes));
            clear.path = Some(path.clone().into());
            let cleared = before.apply(&clear).unwrap();
            assert!(cleared.value().changed, "{fmt:?}");
            let restored = cleared.patch().inverse().apply(cleared.file()).unwrap();
            assert_eq!(restored.to_bytes().unwrap(), original, "{fmt:?}");
            assert!(!cleared.file().apply(&clear).unwrap().value().changed);
            let chart = cleared.file().get(path.as_str()).unwrap();
            assert!(
                chart.view().format().unwrap().all(|p| !matches!(
                    p.key(),
                    "title.x" | "plotArea.x" | "legend.x" | "legend.w"
                ))
            );
        }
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

#[test]
fn automatic_layout_preserves_other_fields_and_replays() {
    let blank = create(FileFormat::Xlsx).unwrap();
    let node = chart().with_props(Props::from_wire(LAYOUT)).unwrap();
    let file = blank.add("/Sheet1", node).unwrap().file;
    assert_eq!(
        file.query("chart[plotArea.layoutTarget=inner]")
            .unwrap()
            .count(),
        1
    );
    let same = set(Props::from_wire([
        ("titleLayout", "0.25,0.02"),
        ("legendLayout", "0.15,0.82,0.7,0.1"),
        ("legend", "bottom"),
    ]));
    assert!(!file.apply(&same).unwrap().value().changed);
    let clear = set(Props::from_wire([
        ("title.x", "auto"),
        ("plotArea.y", "none"),
        ("legend", "top"),
    ]));
    let moved = file.apply(&clear).unwrap();
    let moved = moved.file();
    for (key, expected) in [
        ("title.y", "0.02"),
        ("legend", "top"),
        ("plotArea.x", "0.12"),
        ("plotArea.h", "0.6"),
    ] {
        assert_eq!(
            moved
                .query(format!("chart[{key}={expected}]").as_str())
                .unwrap()
                .count(),
            1
        );
    }
    let dump = moved.dump().unwrap();
    assert!(dump.warnings().is_empty(), "{:?}", dump.warnings());
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let restored = blank.batch(dump.items(), mode).unwrap();
        assert_eq!(
            restored.file().query("chart[legend=top]").unwrap().count(),
            1
        );
        let remove = set(Props::from_wire(LAYOUT.map(|(k, _)| (k, "auto"))));
        let restore = set(Props::from_wire(LAYOUT));
        check(file.batch([&remove, &restore], mode).unwrap().file());
    }
}

#[test]
fn legend_position_and_layout_are_resolved_together() {
    let blank = create(FileFormat::Xlsx).unwrap();
    let file = blank
        .add(
            "/Sheet1",
            chart().with_props(Props::from_wire(LAYOUT)).unwrap(),
        )
        .unwrap()
        .file;
    for (key, value) in [("legend.x", "0.15"), ("legendLayout", "0.15,0.82,0.7,0.1")] {
        let a = ("legend", "top");
        let b = (key, value);
        for props in [[a, b], [b, a]] {
            let edited = file.set(PATH, Props::from_wire(props)).unwrap();
            check(&edited);
            assert_eq!(edited.query("chart[legend=top]").unwrap().count(), 1);
        }
    }
    for props in [
        [("legend", "top"), ("data", "Sales:5,2,1")],
        [("data", "Sales:5,2,1"), ("legend", "top")],
    ] {
        let edited = file.set(PATH, Props::from_wire(props)).unwrap();
        assert_eq!(edited.query("chart[legend.x=0.15]").unwrap().count(), 0);
    }
}

#[test]
fn inline_layout_after_an_automatic_chart_keeps_its_own_frame() {
    let blank = create(FileFormat::Xlsx).unwrap();
    let first = blank.add("/Sheet1", chart()).unwrap();
    let second = NewNode::wire("chart")
        .with_props(Props::from_wire([
            ("data", "East:2,3;West:4,5"),
            ("title", "Net & gross"),
            ("x", "9"),
            ("y", "12"),
            ("legendLayout", "0.1,0.7,0.6,0.2"),
        ]))
        .unwrap();
    let file = first.file.add("/Sheet1", second).unwrap().file;
    let file = open_bytes(file.to_bytes().unwrap()).unwrap();
    let dump = file.dump().unwrap();
    assert_eq!(dump.warnings().len(), 1);
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = blank.batch(dump.items(), mode).unwrap();
        let node = replay.file().get(PATH).unwrap();
        for (key, value) in [
            ("title", "Net & gross"),
            ("x", "9"),
            ("y", "12"),
            ("legend.x", "0.1"),
        ] {
            let field = node
                .view()
                .format()
                .unwrap()
                .find(|p| p.key() == key)
                .unwrap();
            assert_eq!(field.value().to_string(), value);
        }
    }
}

#[test]
fn automatic_x_preserves_y_in_office_and_replays_older_positions() {
    use std::io::{Cursor, Read, Write};
    let blank = create(FileFormat::Xlsx).unwrap();
    let file = blank
        .add(
            "/Sheet1",
            chart().with_props(Props::from_wire(LAYOUT)).unwrap(),
        )
        .unwrap()
        .file;
    let reset = set(Props::from_wire([
        ("plotArea.x", "auto"),
        ("title.x", "auto"),
        ("legend.x", "auto"),
    ]));
    let moved = file.apply(&reset).unwrap();
    let bytes = moved.file().to_bytes().unwrap();
    assert_eq!(
        moved
            .file()
            .apply(&reset)
            .unwrap()
            .file()
            .to_bytes()
            .unwrap(),
        bytes
    );
    let mut source = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
    let mut older = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for i in 0..source.len() {
        let mut part = source.by_index(i).unwrap();
        if part.name().unwrap() != "xl/charts/chart1.xml" {
            older.raw_copy_file(part).unwrap();
            continue;
        }
        let mut xml = String::new();
        part.read_to_string(&mut xml).unwrap();
        let offset = r#"<c:xMode val="factor"/><c:yMode val="edge"/><c:x val="0"/>"#;
        assert_eq!(xml.matches(offset).count(), 3);
        older
            .start_file(
                part.name().unwrap(),
                zip::write::SimpleFileOptions::default(),
            )
            .unwrap();
        let xml = xml.replacen(offset, r#"<c:xMode val="edge"/><c:yMode val="edge"/>"#, 1);
        older
            .write_all(xml.replace(offset, r#"<c:yMode val="edge"/>"#).as_bytes())
            .unwrap();
    }
    let old = open_bytes(older.finish().unwrap().into_inner()).unwrap();
    let same_y = set(Props::from_wire([
        ("plotArea.y", "0.18"),
        ("title.y", "0.02"),
        ("legend.y", "0.82"),
    ]));
    let repaired = old.apply(&same_y).unwrap();
    assert!(repaired.value().changed);
    assert!(!repaired.file().apply(&same_y).unwrap().value().changed);
    assert!(!repaired.file().apply(&reset).unwrap().value().changed);
    for src in [moved.file(), &old] {
        let dump = src.dump().unwrap();
        assert!(dump.warnings().is_empty(), "{:?}", dump.warnings());
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let replay = blank.batch(dump.items(), mode).unwrap();
            for (key, value) in [
                ("plotArea.y", "0.18"),
                ("title.y", "0.02"),
                ("legend.y", "0.82"),
            ] {
                assert_eq!(
                    replay
                        .file()
                        .query(format!("chart[{key}={value}]").as_str())
                        .unwrap()
                        .count(),
                    1
                );
            }
            assert!(!replay.file().apply(&reset).unwrap().value().changed);
        }
    }
}
