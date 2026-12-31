//! Point and series formatting through the four shared chart hosts.
#![cfg(all(feature = "xlsx", feature = "xlsb", feature = "docx", feature = "pptx"))]
use litchi_core::FileFormat;
use litchi_ops::{BatchItem, BatchMode, Code, File, Key, NewNode, Props, create, open_bytes};

fn set(path: &str, fields: &[(&str, &str)]) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.to_owned().into());
    item.props = Some(Props::from_wire(
        fields
            .iter()
            .copied()
            .map(|(k, v)| (k.to_owned(), v.to_owned())),
    ));
    item
}

fn check(file: &File, path: &str, fields: &[(&str, &str)]) {
    let chart = file.get(path).unwrap();
    for &(key, value) in fields {
        let p = chart
            .view()
            .format()
            .unwrap()
            .find(|p| p.key() == key)
            .unwrap_or_else(|| panic!("{path} missing {key}"));
        assert_eq!(p.value().to_string(), value, "{path} {key}");
        assert_eq!(
            file.query(format!("chart[{key}={value}]").as_str())
                .unwrap()
                .count(),
            1,
            "{path} {key}={value}"
        );
    }
}

#[test]
fn numbered_overrides_reopen_replay_and_undo() {
    for (format, parent, child) in [
        (FileFormat::Xlsx, "/Sheet1", None),
        (FileFormat::Xlsb, "/Sheet1", None),
        (
            FileFormat::Docx,
            "/body/p[1]",
            Some(("/body", "paragraph", "text")),
        ),
        (
            FileFormat::Pptx,
            "/slide[1]",
            Some(("/", "slide", "layout")),
        ),
    ] {
        let mut blank = create(format).unwrap();
        if let Some((root, kind, key)) = child {
            blank = blank
                .add(root, NewNode::wire(kind).prop(Key::wire(key), "Blank"))
                .unwrap()
                .file;
        }
        for (kind, data, first, second) in [
            (
                "pie",
                "Sales:1,2,3,4",
                &[
                    ("point4.line", "112233"),
                    ("point2.color", "80112233"),
                    ("point2.explosion", "30"),
                ][..],
                &[
                    ("point4.line", "662266"),
                    ("point2.explosion", "20"),
                    ("point2.color", "0088CC"),
                ][..],
            ),
            (
                "column",
                "East:1,2,3;West:2,3,4",
                &[("point2.color", "123456"), ("point1.line", "224466")],
                &[("point2.color", "ABCDEF"), ("point1.line", "55AACC")],
            ),
            (
                "line",
                "East:1,2,3;West:3,2,1",
                &[
                    ("series2.marker", "circle"),
                    ("point2.marker", "diamond"),
                    ("point2.color", "FF0000"),
                ],
                &[
                    ("point2.color", "00CC00"),
                    ("point2.marker", "triangle"),
                    ("series2.marker", "square"),
                ],
            ),
        ] {
            let chart = NewNode::wire("chart")
                .prop(Key::wire("chartType"), kind)
                .prop(Key::wire("data"), data)
                .with_props(Props::from_wire(first.iter().copied()))
                .unwrap();
            let add = blank
                .add(parent, chart)
                .unwrap_or_else(|e| panic!("{format:?} {kind} {e}"));
            let path = add.path.to_string();
            let bytes = add.file.to_bytes().unwrap();
            let file = open_bytes(bytes.clone()).unwrap();
            check(&file, &path, first);
            let a = set(&path, first);
            let b = set(&path, second);
            assert!(file.apply(&a).unwrap().file().to_bytes().unwrap() == bytes);
            let edit = file.apply(&b).unwrap();
            check(edit.file(), &path, second);
            assert!(
                edit.patch()
                    .inverse()
                    .apply(edit.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == bytes
            );
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                check(file.batch([&b, &a], mode).unwrap().file(), &path, first);
                if child.is_none() {
                    let dump = file.dump().unwrap();
                    assert!(
                        dump.warnings().is_empty(),
                        "{format:?} {kind} {:?}",
                        dump.warnings()
                    );
                    check(
                        blank.batch(dump.items(), mode).unwrap().file(),
                        &path,
                        first,
                    );
                }
            }
            assert_eq!(
                file.remove(path.as_str())
                    .unwrap()
                    .query("chart")
                    .unwrap()
                    .count(),
                0
            );
        }
    }
}

#[test]
fn validate_numbered_overrides_before_writing() {
    let file = create(FileFormat::Xlsx)
        .unwrap()
        .add(
            "/Sheet1",
            NewNode::wire("chart").prop(Key::wire("data"), "A:1,2"),
        )
        .unwrap()
        .file;
    let path = "/Sheet1/chart[1]";
    for (key, value, code) in [
        ("POINT3.color", "FF00AA", Code::UnsupportedProperty),
        ("Point1.Marker", "circle", Code::UnsupportedProperty),
        ("Series1.Marker", "circle", Code::UnsupportedProperty),
        ("series2.Marker", "circle", Code::UnsupportedProperty),
        ("point2.explosion", "5", Code::UnsupportedProperty),
        ("point2.explosion", "401", Code::InvalidValue),
        ("point1.color", "garbage", Code::InvalidValue),
    ] {
        for fields in [
            [("title", "Kept"), (key, value)],
            [(key, value), ("title", "Kept")],
        ] {
            let err = file.apply(set(path, &fields)).unwrap_err();
            assert_eq!((err.code(), err.property_wire()), (code, Some(key)));
        }
    }
    for fields in [
        [("point2.color", "#12345680"), ("point1.line", "80445566")],
        [("point1.line", "80445566"), ("point2.color", "#12345680")],
    ] {
        let edit = file.apply(set(path, &fields)).unwrap();
        check(
            edit.file(),
            path,
            &[("point2.color", "80123456"), ("point1.line", "80445566")],
        );
    }
}

#[test]
fn dense_slice_palettes_and_sparse_points_keep_their_own_positions() {
    for format in [FileFormat::Xlsx, FileFormat::Xlsb] {
        let blank = create(format).unwrap();
        for fields in [
            [
                ("chartType", "pie"),
                ("colors", "114477,223344,556677"),
                ("point2.color", "FF0000"),
            ],
            [
                ("chartType", "scatter"),
                ("series1.marker", "circle"),
                ("markerSize", "8"),
            ],
            [
                ("chartType", "bar"),
                ("point2.color", "FF0000"),
                ("invertIfNeg", "true"),
            ],
        ] {
            let chart = NewNode::wire("chart")
                .prop(Key::wire("data"), "Series:1,-2,3")
                .prop(Key::wire("plotLayout"), "0.1,0.1,0.8,0.8")
                .with_props(Props::from_wire(fields))
                .unwrap();
            let file = blank.add("/Sheet1", chart).unwrap().file;
            let dump = file.dump().unwrap();
            assert!(
                dump.warnings().is_empty(),
                "{format:?} {fields:?} {:?}",
                dump.warnings()
            );
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let replay = blank.batch(dump.items(), mode).unwrap();
                let key = if fields[0].1 == "scatter" {
                    "series1.marker"
                } else {
                    "point2.color"
                };
                let value = if fields[0].1 == "scatter" {
                    "circle"
                } else {
                    "FF0000"
                };
                check(replay.file(), "/Sheet1/chart[1]", &[(key, value)]);
            }
        }
    }
}

#[test]
fn a_blank_cell_is_not_a_zero_valued_point() {
    let file = create(FileFormat::Xlsx).unwrap();
    let file = file.apply(set("/Sheet1/B2", &[("value", "0")])).unwrap();
    let file = file
        .file()
        .apply(set("/Sheet1/B4", &[("value", "2")]))
        .unwrap();
    for fields in [
        vec![("dataRange", "A1:B4")],
        vec![
            ("series1.name", "First"),
            ("series1.values", "Sheet1!B2:B4"),
        ],
    ] {
        let node = NewNode::wire("chart")
            .with_props(Props::from_wire(fields))
            .unwrap();
        let missing = file
            .file()
            .add(
                "/Sheet1",
                node.clone().prop(Key::wire("Point2.Color"), "FF0000"),
            )
            .unwrap_err();
        assert_eq!(
            (missing.code(), missing.property_wire()),
            (Code::UnsupportedProperty, Some("Point2.Color"))
        );
        file.file()
            .add("/Sheet1", node.prop(Key::wire("point1.color"), "123456"))
            .unwrap();
    }
}

#[path = "chart_points/inheritance.rs"]
mod inheritance;

#[path = "chart_points/reference.rs"]
mod reference;

#[path = "chart_points/rules.rs"]
mod rules;

#[path = "chart_points/replay.rs"]
mod replay;
