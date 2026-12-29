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
