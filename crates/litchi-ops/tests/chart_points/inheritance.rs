//! A point override replaces the entire shape or marker in Office.
use super::*;
use std::io::{Cursor, Read};

const PATH: &str = "/Sheet1/chart[1]";

fn xml(file: &File) -> String {
    let mut zip = zip::ZipArchive::new(Cursor::new(file.to_bytes().unwrap())).unwrap();
    let mut text = String::new();
    zip.by_name("xl/charts/chart1.xml")
        .unwrap()
        .read_to_string(&mut text)
        .unwrap();
    text
}

fn build(blank: &File, kind: &'static str, props: &[(&'static str, &'static str)]) -> File {
    let node = NewNode::wire("chart")
        .prop(Key::wire("chartType"), kind)
        .prop(Key::wire("data"), "Sales:4,-8,5,3")
        .with_props(Props::from_wire(props.iter().copied()))
        .unwrap();
    blank.add("/Sheet1", node).unwrap().file
}

fn verify(
    kind: &'static str,
    settings: &[(&'static str, &'static str)],
    edit: (&'static str, &'static str),
    expected: &[&str],
) {
    for format in [FileFormat::Xlsx, FileFormat::Xlsb] {
        let blank = create(format).unwrap();
        let original = build(&blank, kind, settings);
        let bytes = original.to_bytes().unwrap();
        let original = open_bytes(bytes.clone()).unwrap();
        let change = set(PATH, &[edit]);
        let edited = original.apply(&change).unwrap();
        let part = xml(edited.file());
        let point = part
            .split_once("<c:dPt>")
            .unwrap()
            .1
            .split_once("</c:dPt>")
            .unwrap()
            .0;
        for token in expected {
            assert!(
                point.contains(token),
                "{format:?} {kind} {edit:?} missing {token}: {point}"
            );
        }
        assert!(
            edited
                .patch()
                .inverse()
                .apply(edited.file())
                .unwrap()
                .to_bytes()
                .unwrap()
                == bytes
        );
        assert!(!edited.file().apply(&change).unwrap().value().changed);
        let mut both = settings.to_vec();
        both.push(edit);
        for _ in 0..2 {
            let added = build(&blank, kind, &both);
            assert_eq!(xml(&added), part);
            let base = build(&blank, kind, &[]);
            let together = set(PATH, &both);
            let combined = base.apply(&together).unwrap();
            let target = xml(combined.file());
            assert_eq!(
                target
                    .split_once("<c:dPt>")
                    .unwrap()
                    .1
                    .split_once("</c:dPt>")
                    .unwrap()
                    .0,
                point
            );
            both.reverse();
        }
        let dump = edited.file().dump().unwrap();
        assert!(
            dump.warnings().is_empty(),
            "{format:?} {kind} {edit:?} {:?}",
            dump.warnings()
        );
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            assert_eq!(xml(original.batch([&change], mode).unwrap().file()), part);
            assert_eq!(xml(blank.batch(dump.items(), mode).unwrap().file()), part);
        }
    }
}

#[test]
fn an_outline_keeps_the_fill_and_inversion() {
    for kind in ["column", "bar", "bubble"] {
        verify(
            kind,
            &[("series1.color", "00AA00")],
            ("point2.line", "FF0000"),
            &["00AA00", "FF0000"],
        );
    }
    for (setting, flag) in [
        ("true", r#"<c:invertIfNegative val="1"/>"#),
        ("false", r#"<c:invertIfNegative val="0"/>"#),
    ] {
        verify(
            "column",
            &[("invertIfNeg", setting)],
            ("point2.line", "FF0000"),
            &[flag],
        );
    }
}

fn first_point(file: &File) -> String {
    let part = xml(file);
    let (_, point) = part.split_once("<c:dPt>").unwrap();
    point.split_once("</c:dPt>").unwrap().0.into()
}

#[test]
fn an_outline_leaves_a_missing_inversion_missing_until_a_fill_is_set() {
    for format in [FileFormat::Xlsx, FileFormat::Xlsb] {
        for kind in ["column", "columnStacked", "column3d", "bar", "bubble"] {
            let blank = create(format).unwrap();
            let source = build(&blank, kind, &[("series1.color", "00AA00")]);
            assert!(!xml(&source).contains("<c:invertIfNegative"));
            let outlined = source
                .apply(set(PATH, &[("point2.line", "FF0000")]))
                .unwrap();
            let point = first_point(outlined.file());
            assert!(
                !point.contains("invertIfNegative"),
                "{format:?} {kind}: {point}"
            );
            let filled = outlined
                .file()
                .apply(set(PATH, &[("point2.color", "0000FF")]))
                .unwrap();
            let point = first_point(filled.file());
            assert!(
                point.contains(r#"<c:invertIfNegative val="0"/>"#),
                "{format:?} {kind}: {point}"
            );
            assert!(point.contains("0000FF") && point.contains("FF0000"));
            let dump = filled.file().dump().unwrap();
            assert!(dump.warnings().is_empty());
            let replayed = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
            assert_eq!(first_point(replayed.file()), point);
        }
    }
}

#[test]
fn an_outline_and_a_fill_give_the_same_point_in_either_order() {
    for format in [FileFormat::Xlsx, FileFormat::Xlsb] {
        for kind in ["column", "columnStacked", "column3d", "bar", "bubble"] {
            for (line, color) in [
                ("point1.line", "point1.color"),
                ("point2.line", "point2.color"),
            ] {
                let blank = create(format).unwrap();
                let first = build(&blank, kind, &[(line, "FF0000"), (color, "FF8800")]);
                let second = build(&blank, kind, &[(color, "FF8800"), (line, "FF0000")]);
                assert_eq!(xml(&first), xml(&second), "{format:?} {kind} {line}");
                let base = build(&blank, kind, &[]);
                let steps = base
                    .apply(set(PATH, &[(line, "FF0000")]))
                    .unwrap()
                    .file()
                    .apply(set(PATH, &[(color, "FF8800")]))
                    .unwrap();
                assert_eq!(first_point(steps.file()), first_point(&first));
                let again = steps.file().apply(set(PATH, &[(color, "FF8800")]));
                assert!(!again.unwrap().value().changed);
                for file in [&first, steps.file()] {
                    let dump = file.dump().unwrap();
                    assert!(dump.warnings().is_empty(), "{:?}", dump.warnings());
                    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                        let replayed = blank.batch(dump.items(), mode).unwrap();
                        assert_eq!(xml(replayed.file()), xml(file));
                    }
                }
            }
        }
    }
}

#[test]
fn an_outline_keeps_a_gradient() {
    verify(
        "column",
        &[("gradient", "00AA00-FFFF00")],
        ("point2.line", "FF0000"),
        &["<a:gradFill", "00AA00", "FFFF00", "FF0000"],
    );
}

#[test]
fn a_fill_keeps_the_series_outline() {
    verify(
        "column",
        &[("series.outline", "0000FF:2:dash")],
        ("point2.color", "FF0000"),
        &["0000FF", r#"w="25400""#, "dash", "FF0000"],
    );
    verify(
        "column",
        &[("series.outline", "0000FF:2")],
        ("point2.color", "FF0000"),
        &["0000FF", r#"w="25400""#, "FF0000"],
    );
}

#[test]
fn a_symbol_keeps_the_marker_size_and_fill() {
    for kind in ["line", "scatter", "radar"] {
        verify(
            kind,
            &[
                ("marker", "circle"),
                ("markerSize", "14"),
                ("markerColor", "FF8800"),
            ],
            ("point2.marker", "diamond"),
            &["diamond", r#"<c:size val="14""#, "FF8800"],
        );
    }
}

#[test]
fn a_marker_fill_keeps_the_symbol_and_size() {
    verify(
        "line",
        &[("marker", "circle"), ("markerSize", "14")],
        ("point2.color", "FF0000"),
        &["circle", r#"<c:size val="14""#, "FF0000"],
    );
}

#[test]
fn an_automatic_series_keeps_its_marker_size_when_given_a_symbol() {
    let blank = create(FileFormat::Xlsx).unwrap();
    let chart = NewNode::wire("chart")
        .prop(Key::wire("chartType"), "combo")
        .prop(Key::wire("data"), "Sales:4,8,5,3;Plan:2,3,4,5")
        .prop(Key::wire("comboTypes"), "column,line")
        .prop(Key::wire("secondaryAxis"), "2");
    let source = blank.add("/Sheet1", chart.clone()).unwrap().file;
    let changed = source
        .apply(set(PATH, &[("series2.marker", "square")]))
        .unwrap();
    let part = xml(changed.file());
    assert!(part.contains(r#"<c:symbol val="square"/><c:size val="9"/>"#));
    let added = blank
        .add("/Sheet1", chart.prop(Key::wire("series2.marker"), "square"))
        .unwrap();
    assert_eq!(xml(&added.file), part);
    assert!(changed.file().dump().unwrap().warnings().is_empty());
}

#[test]
fn missing_points_explain_the_value_position() {
    let blank = create(FileFormat::Xlsx).unwrap();
    let node = NewNode::wire("chart").prop(Key::wire("data"), "Sales:4,8,5,3");
    let key = "Point5.Color";
    let file = blank.add("/Sheet1", node.clone()).unwrap().file;
    for error in [
        blank
            .add("/Sheet1", node.prop(Key::wire(key), "FF0000"))
            .unwrap_err(),
        file.apply(set(PATH, &[(key, "FF0000")])).unwrap_err(),
    ] {
        assert_eq!(
            (error.code(), error.property_wire()),
            (Code::UnsupportedProperty, Some(key))
        );
        assert!(
            error.message().contains("no value at this position"),
            "{error}"
        );
    }
}

#[test]
fn replay_does_not_apply_an_inherited_fill_as_an_override() {
    for format in [FileFormat::Xlsx, FileFormat::Xlsb] {
        let blank = create(format).unwrap();
        for (kind, data, style, value) in [
            ("column", "A:4,-8", "invertIfNeg", "true"),
            ("column", "A:4,-8", "invertIfNeg", "false"),
            ("column", "A:4,8;B:2,3", "series2.color", "0077CC"),
            ("column", "A:4,8;B:2,3", "legend", "top"),
            ("line", "A:4,8", "marker", "circle"),
            ("line", "A:4,8", "marker", "circle:14:FF8800"),
        ] {
            let mut chart = NewNode::wire("chart")
                .prop(Key::wire("chartType"), kind)
                .prop(Key::wire("data"), data)
                .prop(Key::wire(style), value)
                .prop(Key::wire("point2.line"), "FF0000");
            if kind == "column" {
                chart = chart.prop(Key::wire("series1.color"), "00AA00");
            }
            let file = blank.add("/Sheet1", chart).unwrap().file;
            let dump = file.dump().unwrap();
            assert!(
                dump.warnings().is_empty(),
                "{format:?} {style}={value} {:?}",
                dump.warnings()
            );
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                assert_eq!(
                    xml(blank.batch(dump.items(), mode).unwrap().file()),
                    xml(&file)
                );
            }
        }
    }
}

#[test]
fn a_slide_point_can_override_inversion_with_the_reported_color() {
    let slide = create(FileFormat::Pptx)
        .unwrap()
        .add(
            "/",
            NewNode::wire("slide").prop(Key::wire("layout"), "Blank"),
        )
        .unwrap();
    let chart = slide
        .file
        .add(
            "/slide[1]",
            NewNode::wire("chart")
                .prop(Key::wire("data"), "Sales:4,-8,5")
                .prop(Key::wire("series1.color"), "00AA00"),
        )
        .unwrap();
    let path = chart.path.to_string();
    let outline = set(&path, &[("point2.line", "FF0000")]);
    let fill = set(&path, &[("point2.color", "00AA00")]);
    let outlined = chart.file.apply(&outline).unwrap();
    let bytes = outlined.file().to_bytes().unwrap();
    let file = open_bytes(bytes.clone()).unwrap();
    check(&file, &path, &[("point2.color", "00AA00")]);
    let edited = file.apply(&fill).unwrap();
    assert!(edited.value().changed);
    let expected = edited.file().to_bytes().unwrap();
    let mut zip = zip::ZipArchive::new(Cursor::new(&expected)).unwrap();
    let mut text = String::new();
    zip.by_name("ppt/charts/chart1.xml")
        .unwrap()
        .read_to_string(&mut text)
        .unwrap();
    assert!(
        text.contains(r#"<c:dPt><c:idx val="1"/><c:invertIfNegative val="0"/>"#),
        "{text}"
    );
    assert!(
        edited
            .patch()
            .inverse()
            .apply(edited.file())
            .unwrap()
            .to_bytes()
            .unwrap()
            == bytes
    );
    assert!(
        edited
            .file()
            .apply(&fill)
            .unwrap()
            .file()
            .to_bytes()
            .unwrap()
            == expected
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        assert!(
            file.batch([&fill, &fill], mode)
                .unwrap()
                .file()
                .to_bytes()
                .unwrap()
                == expected
        );
    }
}
