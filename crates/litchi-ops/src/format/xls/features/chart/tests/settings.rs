use super::{families, property};
use crate::{BatchItem, BatchMode, Code, File, Key, Props, open_bytes};
use std::path::Path;

fn setting(key: &'static str, value: &'static str) -> Props<'static> {
    Props::new().with(Key::wire(key), value)
}

fn item(path: &str, props: Props<'static>) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.to_owned().into());
    item.props = Some(props);
    item
}

fn classic(name: &str) -> File {
    crate::open(
        Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data")
            .join(name),
    )
    .unwrap()
}

/// Set, reopen, repeat and undo, then return to the old value in one batch.
fn cycle(file: &File, path: &str, key: &'static str, old: &'static str, new: &'static str) {
    let before = file.to_bytes().unwrap();
    assert_eq!(property(file, path, key).as_deref(), Some(old), "{key}");
    assert_eq!(
        file.set(path, setting(key, old))
            .unwrap()
            .to_bytes()
            .unwrap(),
        before,
        "equal {key}"
    );
    let commit = file
        .edit(|tx| tx.set(path, setting(key, new)))
        .unwrap_or_else(|error| panic!("{key}={new}: {error}"));
    let bytes = commit.file().to_bytes().unwrap();
    let reopened = open_bytes(bytes.clone()).unwrap();
    assert_eq!(
        property(&reopened, path, key).as_deref(),
        Some(new),
        "{key}"
    );
    assert_eq!(
        reopened
            .set(path, setting(key, new))
            .unwrap()
            .to_bytes()
            .unwrap(),
        bytes,
        "repeat {key}"
    );
    let undone = commit.patch().inverse().apply(commit.file()).unwrap();
    assert_eq!(undone.to_bytes().unwrap(), before, "undo {key}");
    let result = file
        .batch(
            [item(path, setting(key, new)), item(path, setting(key, old))],
            BatchMode::Atomic,
        )
        .unwrap();
    assert_eq!(property(result.file(), path, key).as_deref(), Some(old));
}

#[test]
fn axis_settings_on_charts_reopen_repeat_and_undo() {
    let file = families();
    for (sheet, key, old, new) in [
        (1, "catAxisVisible", "true", "false"),
        (1, "valAxisVisible", "true", "false"),
        (1, "majorTickMark", "none", "cross"),
        (1, "minorTickMark", "none", "in"),
        (1, "tickLabelPos", "nextTo", "low"),
        (1, "crosses", "autoZero", "max"),
        (6, "crosses", "autoZero", "max"),
        (1, "crossBetween", "between", "midCat"),
        (2, "crossBetween", "midCat", "between"),
        (1, "labelOffset", "100", "40"),
        (17, "plotvisonly", "true", "false"),
        (1, "legend", "bottom", "none"),
        (17, "legend", "bottom", "none"),
    ] {
        cycle(&file, &format!("/sheet[{sheet}]/chart[1]"), key, old, new);
    }
    let path = "/sheet[18]/chart[1]/axis[3]";
    cycle(&file, path, "visible", "false", "true");
}

#[test]
fn values_without_an_original_can_be_set_and_undone() {
    let file = families();
    let before = file.to_bytes().unwrap();
    for (path, key, new, value) in [
        ("/sheet[1]/chart[1]", "crossesAt", "3", "3"),
        ("/sheet[6]/chart[1]", "crossesAt", "2.5", "2.5"),
        ("/sheet[1]/chart[1]", "logBase", "true", "10"),
        ("/sheet[1]/chart[1]", "labelRotation", "-45", "-45"),
        ("/sheet[1]/chart[1]", "tickLabelSkip", "3", "3"),
        (
            "/sheet[1]/chart[1]",
            "axisNumFmt",
            "#,##0.0 \"x\"",
            "#,##0.0 \"x\"",
        ),
        ("/sheet[1]/chart[1]/axis[1]", "labelRotation", "60", "60"),
        ("/sheet[18]/chart[1]/axis[4]", "format", "0.00%", "0.00%"),
        ("/sheet[18]/chart[1]/axis[4]", "logBase", "10", "10"),
    ] {
        assert_eq!(property(&file, path, key), None, "{key}");
        let commit = file.edit(|tx| tx.set(path, setting(key, new))).unwrap();
        let bytes = commit.file().to_bytes().unwrap();
        let reopened = open_bytes(bytes.clone()).unwrap();
        assert_eq!(property(&reopened, path, key).as_deref(), Some(value));
        let repeated = reopened.set(path, setting(key, new)).unwrap();
        assert_eq!(repeated.to_bytes().unwrap(), bytes, "repeat {key}");
        let undone = commit.patch().inverse().apply(commit.file()).unwrap();
        assert_eq!(undone.to_bytes().unwrap(), before, "undo {key}");
    }
}

#[test]
fn key_order_does_not_change_the_chart() {
    let file = families();
    let path = "/sheet[1]/chart[1]";
    let pairs: [(&'static str, &'static str); 10] = [
        ("logBase", "10"),
        ("axisMin", "1"),
        ("axisMax", "1000"),
        ("crossesAt", "2"),
        ("majorTickMark", "out"),
        ("catAxisVisible", "false"),
        ("axisNumFmt", "0.000"),
        ("gridlines", "00FF00:2:dash"),
        ("chartborder", "FF0000:1.5"),
        ("lineWidth", "3"),
    ];
    let set = |pairs: &mut dyn Iterator<Item = &(&'static str, &'static str)>| {
        let props = pairs.fold(Props::new(), |p, (k, v)| p.with(Key::wire(*k), *v));
        file.set(path, props).unwrap()
    };
    let forward = set(&mut pairs.iter());
    let backward = set(&mut pairs.iter().rev());
    for (key, value) in pairs.iter().take(7) {
        assert_eq!(
            property(&forward, path, key).as_deref(),
            Some(*value),
            "{key}"
        );
        assert_eq!(
            property(&backward, path, key).as_deref(),
            Some(*value),
            "{key}"
        );
    }
    let series = "/sheet[1]/chart[1]/series[2]";
    assert_eq!(
        property(&backward, series, "lineWidth").as_deref(),
        Some("3")
    );
    // Ticks apply to the axes that remain visible.
    let hidden = "/sheet[1]/chart[1]/axis[1]";
    assert_eq!(
        property(&forward, hidden, "visible").as_deref(),
        Some("false")
    );
}

#[test]
fn series_keys_reach_every_plotted_series() {
    let file = families();
    // Trendlines and error bars are series of their own in BIFF.
    let chart = "/sheet[1]/chart[1]";
    let edited = file
        .set(
            chart,
            Props::new()
                .with(Key::wire("lineWidth"), "1.5")
                .with(Key::wire("dash"), "dash")
                .with(Key::wire("series2.name"), "Second")
                .with(Key::wire("colors"), "FF0000,00FF00"),
        )
        .unwrap();
    let edited = open_bytes(edited.to_bytes().unwrap()).unwrap();
    let read = |file: &File, i: usize, key| property(file, &format!("{chart}/series[{i}]"), key);
    for i in 1..=3 {
        assert_eq!(read(&edited, i, "lineWidth").as_deref(), Some("1.5"));
        assert_eq!(read(&edited, i, "lineDash").as_deref(), Some("dash"));
    }
    assert_eq!(read(&edited, 1, "color").as_deref(), Some("FF0000"));
    assert_eq!(read(&edited, 2, "color").as_deref(), Some("00FF00"));
    assert_eq!(read(&edited, 3, "color"), read(&file, 3, "color"));
    assert_eq!(read(&edited, 2, "name").as_deref(), Some("Second"));
    for i in 4..=10 {
        assert_eq!(read(&edited, i, "lineWidth"), read(&file, i, "lineWidth"));
    }
    for (key, value, code) in [
        ("series9.name", "x", Code::OutOfRange),
        ("marker", "circle:5:FF0000:x", Code::InvalidValue),
        ("invertIfNeg", "true", Code::UnsupportedProperty),
        ("showMarkers", "true", Code::UnsupportedProperty),
        ("data", "A:1,2", Code::UnsupportedProperty),
    ] {
        let error = file.set(chart, setting(key, value)).unwrap_err();
        assert_eq!(error.code(), code, "{key}");
        assert_eq!(error.property_wire(), Some(key));
    }
    let conflict = Props::new()
        .with(Key::wire("marker"), "circle:5")
        .with(Key::wire("markerSize"), "6");
    assert!(file.set(chart, conflict).is_err());
}

#[test]
fn unsupported_axis_values_name_the_callers_key() {
    let file = families();
    for (path, key, value, code) in [
        (
            "/sheet[1]/chart[1]",
            "crosses",
            "min",
            Code::UnsupportedProperty,
        ),
        (
            "/sheet[1]/chart[1]",
            "CROSSES",
            "middle",
            Code::InvalidValue,
        ),
        (
            "/sheet[1]/chart[1]",
            "logBase",
            "2",
            Code::UnsupportedProperty,
        ),
        ("/sheet[1]/chart[1]", "logBase", "1", Code::InvalidValue),
        (
            "/sheet[1]/chart[1]",
            "dispUnits",
            "thousands",
            Code::UnsupportedProperty,
        ),
        (
            "/sheet[1]/chart[1]",
            "labelRotation",
            "91",
            Code::InvalidValue,
        ),
        (
            "/sheet[1]/chart[1]",
            "labelRotation",
            "1.5",
            Code::UnsupportedProperty,
        ),
        (
            "/sheet[1]/chart[1]",
            "tickLabelSkip",
            "40000",
            Code::UnsupportedProperty,
        ),
        (
            "/sheet[1]/chart[1]",
            "axisLine",
            "FF0000:x",
            Code::InvalidValue,
        ),
        (
            "/sheet[1]/chart[1]",
            "axisLine",
            "accent1",
            Code::UnsupportedProperty,
        ),
        (
            "/sheet[3]/chart[1]",
            "crosses",
            "max",
            Code::UnsupportedProperty,
        ),
        (
            "/sheet[3]/chart[1]",
            "axisVisible",
            "false",
            Code::UnsupportedProperty,
        ),
        (
            "/sheet[6]/chart[1]",
            "crossBetween",
            "midCat",
            Code::UnsupportedProperty,
        ),
        (
            "/sheet[6]/chart[1]",
            "labelOffset",
            "10",
            Code::UnsupportedProperty,
        ),
        (
            "/sheet[17]/chart[1]",
            "crossesAt",
            "3",
            Code::UnsupportedProperty,
        ),
        (
            "/sheet[1]/chart[1]/axis[1]",
            "logBase",
            "10",
            Code::UnsupportedProperty,
        ),
        (
            "/sheet[1]/chart[1]/axis[1]",
            "labelOffset",
            "10",
            Code::UnsupportedProperty,
        ),
    ] {
        let error = file.set(path, setting(key, value)).unwrap_err();
        assert_eq!(error.code(), code, "{key}={value}");
        assert_eq!(error.property_wire(), Some(key), "{key}={value}");
    }
    let both = setting("crosses", "max").with(Key::wire("crossesAt"), "2");
    let error = file.set("/sheet[1]/chart[1]", both).unwrap_err();
    assert!(error.to_string().contains("choose crosses or crossesAt"));
}

#[test]
fn classic_charts_without_streams_take_axis_settings() {
    let file = classic("ole/xls/SimpleChart.xls");
    let path = "/sheet[1]/chart[1]";
    let edited = file
        .set(
            path,
            Props::new()
                .with(Key::wire("axisLine"), "FF0000:2")
                .with(Key::wire("gridlines"), "none")
                .with(Key::wire("minorGridlines"), "0000FF")
                .with(Key::wire("labelRotation"), "90")
                .with(Key::wire("valAxisVisible"), "false"),
        )
        .unwrap();
    let edited = open_bytes(edited.to_bytes().unwrap()).unwrap();
    for (key, value) in [
        ("labelRotation", "90"),
        ("valAxisVisible", "false"),
        ("gridlines", "none"),
        ("minorGridlines", "true"),
    ] {
        assert_eq!(
            property(&edited, path, key).as_deref(),
            Some(value),
            "{key}"
        );
    }
}

#[test]
fn a_removed_legend_can_be_added_on_any_side() {
    let file = families();
    let path = "/sheet[1]/chart[1]";
    let none = file.set(path, setting("legend", "none")).unwrap();
    for side in ["bottom", "topRight", "top", "right", "left"] {
        let edited = none.set(path, setting("legend", side)).unwrap();
        let edited = open_bytes(edited.to_bytes().unwrap()).unwrap();
        assert_eq!(property(&edited, path, "legend").as_deref(), Some(side));
        let moved = edited.set(path, setting("legend", "right")).unwrap();
        assert_eq!(property(&moved, path, "legend").as_deref(), Some("right"));
        let gone = moved.set(path, setting("legend", "none")).unwrap();
        assert_eq!(gone.to_bytes().unwrap(), none.to_bytes().unwrap());
    }
}

#[test]
fn logarithmic_bounds_read_back_as_set() {
    let file = families();
    let path = "/sheet[1]/chart[1]";
    let log = file.set(path, setting("logBase", "10")).unwrap();
    for value in [
        "0.0001", "0.001", "0.3", "0.7", "1", "2", "3", "5", "7", "9", "10", "15", "20", "50",
        "99.5", "100", "500", "750", "1000", "123456",
    ] {
        for props in [
            setting("axisMin", value),
            setting("axisMax", value),
            setting("axisMin", value).with(Key::wire("logBase"), "10"),
        ] {
            let key = props.iter().next().unwrap().0.as_str().to_owned();
            let edited = log.set(path, props.clone()).unwrap();
            let bytes = edited.to_bytes().unwrap();
            let edited = open_bytes(bytes.clone()).unwrap();
            assert_eq!(property(&edited, path, &key).as_deref(), Some(value));
            let again = edited.set(path, props).unwrap();
            assert_eq!(again.to_bytes().unwrap(), bytes, "{key}={value}");
            let linear = edited.set(path, setting("logBase", "linear")).unwrap();
            assert_eq!(property(&linear, path, &key).as_deref(), Some(value));
            assert_eq!(property(&linear, path, "logBase"), None);
        }
    }
    let both = setting("axisMin", "2").with(Key::wire("axisMax"), "500");
    let edited = file
        .set(path, both.with(Key::wire("logBase"), "10"))
        .unwrap();
    for axis in [path, "/sheet[1]/chart[1]/axis[2]"] {
        assert_eq!(property(&edited, axis, "axisMin").as_deref(), Some("2"));
        assert_eq!(property(&edited, axis, "axisMax").as_deref(), Some("500"));
    }
}

#[test]
fn refused_logarithmic_bounds_name_their_own_key() {
    let classic = classic("ole/xls/SimpleChart.xls");
    let path = "/sheet[1]/chart[1]";
    let log = classic.set(path, setting("logBase", "10")).unwrap();
    for (min, max, key) in [
        ("1", "500", "AxisMax"),
        ("2", "1000", "axisMin"),
        ("2", "500", "axisMin"),
    ] {
        let props = Props::new()
            .with(Key::wire("AxisMax"), max)
            .with(Key::wire("axisMin"), min);
        let error = log.set(path, props).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty, "{min}..{max}");
        assert_eq!(error.property_wire(), Some(key), "{min}..{max}");
    }
    let error = log.set(path, setting("axisMin", "-1")).unwrap_err();
    assert_eq!(error.property_wire(), Some("axisMin"));
    let error = log
        .set(
            path,
            setting("axisMin", "10").with(Key::wire("axisMax"), "1"),
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::InvalidValue);
}

#[test]
fn a_border_can_be_removed() {
    for (file, sheet) in [(families(), 1), (classic("ole/xls/SimpleChart.xls"), 1)] {
        let path = format!("/sheet[{sheet}]/chart[1]");
        for key in ["chartborder", "plotborder"] {
            let none = file.set(&path, setting(key, "none")).unwrap();
            let bytes = none.to_bytes().unwrap();
            let again = none.set(&path, setting(key, " None ")).unwrap();
            assert_eq!(again.to_bytes().unwrap(), bytes, "{key}");
            let red = none.set(&path, setting(key, "FF0000:1")).unwrap();
            assert_ne!(red.to_bytes().unwrap(), bytes, "{key}");
            let gone = red.set(&path, setting(key, "none")).unwrap();
            assert_ne!(gone.to_bytes().unwrap(), red.to_bytes().unwrap(), "{key}");
        }
    }
}

#[test]
fn a_hidden_axis_takes_no_line() {
    let file = families();
    let path = "/sheet[1]/chart[1]";
    let hidden = file.set(path, setting("catAxisVisible", "false")).unwrap();
    let same = hidden.set(path, setting("catAxisLine", "none")).unwrap();
    assert_eq!(same.to_bytes().unwrap(), hidden.to_bytes().unwrap());
    let error = hidden
        .set(path, setting("catAxisLine", "FF0000"))
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some("catAxisLine"));
    assert!(error.to_string().contains("hidden axis"));
}

#[test]
fn axis_formats_are_read_without_the_cells() {
    let path = "/sheet[1]/chart[1]/axis[2]";
    let file = families().set(path, setting("format", "0.00%")).unwrap();
    let mut bytes = file.to_bytes().unwrap();
    // A string cell renamed to a longer number cell fails every full parse.
    let cell = |w: &[u8]| w[..4] == [0xfd, 0, 10, 0] && w[5] == 0 && w[7] == 0 && w[12..] == [0; 2];
    let at = bytes.windows(14).position(cell).unwrap();
    bytes[at..at + 2].copy_from_slice(&[3, 2]);
    let folder = tempfile::tempdir().unwrap();
    let source = folder.path().join("cells.xls");
    std::fs::write(&source, bytes).unwrap();
    let file = crate::open(source).unwrap();
    assert!(file.get("/sheet[1]/A1").is_err());
    assert_eq!(property(&file, path, "format").as_deref(), Some("0.00%"));
}

#[test]
fn a_scale_change_keeps_the_chart_editable() {
    let chart = "/sheet[6]/chart[1]";
    let axis = "/sheet[6]/chart[1]/axis[1]";
    let set = |file: File, path, key, value| {
        let file = file.set(path, setting(key, value)).unwrap();
        open_bytes(file.to_bytes().unwrap()).unwrap()
    };
    for at in ["0", "-0", "-5"] {
        let file = set(families(), chart, "crossesAt", at);
        let file = set(file, axis, "logBase", "10");
        assert_eq!(property(&file, chart, "crossesAt").as_deref(), Some("0"));
        let file = set(file, chart, "crossesAt", "100");
        let file = set(file, axis, "logBase", "linear");
        assert_eq!(property(&file, chart, "crossesAt").as_deref(), Some("100"));
    }
    for (key, other, bound) in [("axisMin", "axisMax", "5"), ("axisMax", "axisMin", "-5")] {
        let path = "/sheet[1]/chart[1]";
        let file = set(families(), path, other, bound);
        let zero = set(file.clone(), path, key, "0").to_bytes().unwrap();
        assert_eq!(set(file, path, key, "-0").to_bytes().unwrap(), zero);
    }
}

#[test]
fn refusals_on_a_logarithmic_axis_name_the_reason() {
    let path = "/sheet[1]/chart[1]";
    let file = families().set(path, setting("logBase", "10")).unwrap();
    for (key, value, reason) in [
        ("axisMin", "0", "minimum must be greater than 0"),
        ("axisMax", "0", "maximum must be greater than 0"),
        ("majorUnit", "5", "no editable tick intervals"),
    ] {
        let error = file.set(path, setting(key, value)).unwrap_err().to_string();
        assert!(error.contains(reason), "{key}: {error}");
    }
}

#[test]
fn a_secondary_category_axis_has_no_label_settings() {
    let path = "/sheet[18]/chart[1]/axis[3]";
    let file = families().set(path, setting("visible", "true")).unwrap();
    for (key, value) in [("labelRotation", "-45"), ("format", "0.000")] {
        let error = file.set(path, setting(key, value)).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert!(error.to_string().contains("shows no labels"), "{error}");
        let typed = Key::wire(key.to_uppercase());
        let props = Props::new().with(typed.clone(), value);
        let error = file.set(path, props).unwrap_err();
        assert_eq!(error.property(), Some(typed));
        // The axes of the primary group and the secondary value axis have them.
        for other in [2, 4] {
            let path = format!("/sheet[18]/chart[1]/axis[{other}]");
            file.set(path.as_str(), setting(key, value)).unwrap();
        }
    }
}

#[test]
fn a_series_axis_takes_label_settings() {
    for sheet in [5, 11, 12, 13] {
        let path = format!("/sheet[{sheet}]/chart[1]/axis[3]");
        for (key, value) in [("labelRotation", "-45"), ("format", "0.00")] {
            let file = families().set(path.as_str(), setting(key, value)).unwrap();
            let file = open_bytes(file.to_bytes().unwrap()).unwrap();
            assert_eq!(property(&file, &path, key).as_deref(), Some(value));
        }
    }
}

#[test]
fn a_secondary_category_axis_with_a_text_format_takes_label_settings() {
    // Turn the label interval of the axis into a text stream of equal size.
    const TICK: [u8; 9] = [0x1e, 0x10, 0x1e, 0, 2, 0, 3, 1, 0];
    let mut bytes = families().to_bytes().unwrap();
    let at = bytes.windows(9).position(|b| b == TICK).unwrap();
    let interval = [0x9e, 8, 40, 0, 0x9e, 8];
    let next = bytes[at..].windows(6).position(|b| b == interval).unwrap();
    let record = &mut bytes[at + next..][..44];
    record[0] = 0xa5;
    record[4] = 0xa5;
    record[8..].fill(0);
    record[20] = 20;
    record[24..].copy_from_slice(b"<a:bodyPr rot=\"00\"/>");
    let file = open_bytes(bytes).unwrap();
    let path = "/sheet[18]/chart[1]/axis[3]";
    for (key, value) in [("labelRotation", "-45"), ("format", "0.00")] {
        let file = file.set(path, setting(key, value)).unwrap();
        let bytes = file.to_bytes().unwrap();
        let file = open_bytes(bytes.clone()).unwrap();
        assert_eq!(property(&file, path, key).as_deref(), Some(value));
        let same = file.set(path, setting(key, value)).unwrap();
        assert_eq!(same.to_bytes().unwrap(), bytes);
    }
}

#[test]
fn equal_fills_change_nothing() {
    for (name, paths) in [
        ("WithChart", &["/sheet[2]/chart[1]"][..]),
        (
            "WithTwoCharts",
            &["/sheet[2]/chart[1]", "/sheet[3]/chart[1]"],
        ),
        (
            "WithThreeCharts",
            &[
                "/sheet[2]/chart[1]",
                "/sheet[2]/chart[2]",
                "/sheet[3]/chart[1]",
            ],
        ),
    ] {
        let file = classic(&format!("ole/xls/{name}.xls"));
        let before = file.to_bytes().unwrap();
        for path in paths {
            for key in ["chartFill", "plotFill"] {
                let value = property(&file, path, key).unwrap();
                let props = Props::new().with(Key::wire(key), value);
                let same = file.set(*path, props).unwrap();
                assert!(same.to_bytes().unwrap() == before, "{name} {path} {key}");
            }
        }
    }
}
