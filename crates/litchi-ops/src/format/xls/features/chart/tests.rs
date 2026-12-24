use crate::{BatchItem, BatchMode, Code, File, Key, Props, open_bytes, props};
use std::path::Path;

fn families() -> File {
    crate::open(
        Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/microsoft-office/excel/excel-chart-families.xls"),
    )
    .unwrap()
}

fn property(file: &File, path: &str, key: &str) -> Option<String> {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .map(|p| p.to_string())
}

#[test]
fn excel_plot_settings_reopen_repeat_and_undo() {
    let file = families();
    let before = file.to_bytes().unwrap();
    for (sheet, key, old, new) in [
        (1, "legend", "bottom", "right"),
        (4, "legend", "top", "left"),
        (1, "legend.overlay", "false", "true"),
        (1, "chartFill", "bg1", "#125678"),
        (1, "plotFill", "none", "#FF0000"),
        (2, "dispBlanksAs", "zero", "gap"),
        (2, "dispBlanksAs", "zero", "span"),
        (3, "dispBlanksAs", "gap", "zero"),
        (11, "dispBlanksAs", "zero", "span"),
        (14, "dispBlanksAs", "gap", "zero"),
        (15, "dispBlanksAs", "gap", "zero"),
        (16, "dispBlanksAs", "gap", "zero"),
        (10, "gapdepth", "150", "220"),
        (7, "bubbleScale", "100", "240"),
        (3, "firstSliceAngle", "0", "120"),
        (3, "explosion", "0", "25"),
        (14, "holeSize", "50", "72"),
    ] {
        let path = format!("/sheet[{sheet}]/chart[1]");
        let setting = |s: &'static str| Props::new().with(Key::wire(key), s);
        assert_eq!(property(&file, &path, key).as_deref(), Some(old), "{key}");
        assert_eq!(
            file.set(path.as_str(), setting(old))
                .unwrap()
                .to_bytes()
                .unwrap(),
            before,
            "equal {key}"
        );
        let commit = file.edit(|tx| tx.set(path.as_str(), setting(new))).unwrap();
        let bytes = commit.file().to_bytes().unwrap();
        let reopened = open_bytes(bytes.clone()).unwrap();
        assert_eq!(
            property(&reopened, &path, key).as_deref(),
            Some(new),
            "{key}"
        );
        assert_eq!(
            reopened
                .set(path.as_str(), setting(new))
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes,
            "repeat {key}"
        );
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            before,
            "undo {key}"
        );
        let item = |v| {
            let mut item = BatchItem::new("set");
            item.path = Some(path.as_str().into());
            item.props = Some(setting(v));
            item
        };
        let result = file
            .batch([item(new), item(old)], BatchMode::Atomic)
            .unwrap();
        assert_eq!(
            property(result.file(), &path, key).as_deref(),
            Some(old),
            "batch {key}"
        );
    }
}

#[test]
fn frames_are_distinct_from_legend_and_series() {
    let file = families();
    let path = "/sheet[1]/chart[1]";
    for props in [
        props! {Key::wire("chartareafill")=>"#123456FF",Key::wire("plotFill")=>"FF0000",Key::wire("legend")=>"tr",Key::wire("legend.overlay")=>true},
        props! {Key::wire("legend.overlay")=>true,Key::wire("legend")=>"tr",Key::wire("plotareafill")=>"FF0000",Key::wire("chartFill")=>"FF123456"},
    ] {
        let edited = file.set(path, props.clone()).unwrap();
        let bytes = edited.to_bytes().unwrap();
        let after = open_bytes(bytes.clone()).unwrap();
        for (key, v) in [
            ("chartFill", "#123456"),
            ("plotFill", "#FF0000"),
            ("legend", "topRight"),
            ("legend.overlay", "true"),
        ] {
            assert_eq!(property(&after, path, key).as_deref(), Some(v), "{key}");
            let other = "/sheet[2]/chart[1]";
            assert_eq!(property(&after, other, key), property(&file, other, key));
        }
        assert_eq!(after.set(path, props).unwrap().to_bytes().unwrap(), bytes);
        let series = "/sheet[1]/chart[1]/series[1]";
        assert_eq!(
            property(&after, series, "outlineColor"),
            property(&file, series, "outlineColor")
        );
    }
}

#[test]
fn refusals_preserve_the_callers_key() {
    let file = families();
    let path = "/sheet[1]/chart[1]";
    for (key, val, code) in [
        ("chartAreaFill", "#12345680", Code::UnsupportedProperty),
        ("plotFill", "FF0000-0000FF:45", Code::UnsupportedProperty),
        ("plotFill", "accent1", Code::UnsupportedProperty),
        ("chartFill", "garbage", Code::InvalidValue),
        ("holeSize", "91", Code::InvalidValue),
        ("HoleSize", "55", Code::UnsupportedProperty),
        ("legend", "garbage", Code::InvalidValue),
        ("dispBlanksAs", "false", Code::InvalidValue),
        ("legend", "none", Code::UnsupportedProperty),
    ] {
        let err = file
            .set(
                path,
                Props::new()
                    .with(Key::wire("legend.overlay"), true)
                    .with(Key::wire(key), val),
            )
            .unwrap_err();
        assert_eq!(err.code(), code, "{key}");
        assert_eq!(err.property_wire(), Some(key));
    }
    for pair in [
        ("chartFill", "chartareafill"),
        ("chartareafill", "chartFill"),
    ] {
        assert!(
            file.set(
                path,
                Props::new()
                    .with(Key::wire(pair.0), "FF0000")
                    .with(Key::wire(pair.1), "none")
            )
            .is_err()
        );
    }
}

#[test]
fn classic_plot_fill_reads_staged_edits_and_dump_warns_once() {
    let file = crate::open(
        Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data/ole/xls/SimpleChart.xls"),
    )
    .unwrap();
    let path = "/sheet[1]/chart[1]";
    let item = |v: &'static str| {
        let mut item = BatchItem::new("set");
        item.path = Some(path.into());
        item.props = Some(Props::new().with(Key::wire("plotFill"), v));
        item
    };
    let result = file
        .batch([item("none"), item("#C0C0C0")], BatchMode::Atomic)
        .unwrap();
    assert_eq!(
        property(result.file(), path, "plotFill").as_deref(),
        Some("#C0C0C0")
    );
    let dump = result.file().dump().unwrap();
    assert_eq!(
        dump.warnings()
            .iter()
            .filter(|w| w.message() == "dump skipped charts on /sheet[1]")
            .count(),
        1
    );
    assert!(
        dump.items()
            .iter()
            .all(|item| item.path.as_deref().is_none_or(|p| !p.contains("/chart[")))
    );
}

#[test]
fn frame_defaults_are_independent_of_the_chart_background() {
    let file = families();
    let path = "/sheet[1]/chart[1]";
    for props in [
        props! {Key::wire("chartAreaFill")=>"background1",Key::wire("plotFill")=>"none"},
        props! {Key::wire("plotFill")=>"none",Key::wire("chartFill")=>"BG1"},
    ] {
        let before = file.to_bytes().unwrap();
        assert!(file.set(path, props.clone()).unwrap().to_bytes().unwrap() == before);
        let changed = file
            .set(path, props! {Key::wire("chartFill")=>"red"})
            .unwrap();
        let after = changed.set(path, props).unwrap();
        assert_eq!(property(&after, path, "chartFill").as_deref(), Some("bg1"));
        assert_eq!(property(&after, path, "plotFill").as_deref(), Some("none"));
    }
}
