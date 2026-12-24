use crate::{BatchItem, BatchMode, Code, File, Key, Props, open_bytes, props};
use std::path::Path;

const FIRST: &str = "/sheet[1]/chart[1]/series[1]";
const OTHER: &str = "/sheet[1]/chart[1]/series[2]";
const SALES: &str = "microsoft-office/excel/excel-values-formulas-chart.xls";
const FAMILIES: &str = "microsoft-office/excel/excel-chart-families.xls";

fn open(name: &str) -> File {
    crate::open(
        Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data")
            .join(name),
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
fn links_refresh_the_selected_chart_cache_and_undo_exactly() {
    let source = open(SALES);
    let before = source.to_bytes().unwrap();
    let update = props! {Key::wire("name")=>"Sheet1!C1",Key::wire("values")=>"Sheet1!$C$2:$C$5",Key::wire("categories")=>"'Sheet1'!E2:E5"};
    let commit = source.edit(|tx| tx.set(FIRST, update.clone())).unwrap();
    let bytes = commit.file().to_bytes().unwrap();
    let reopened = open_bytes(bytes.clone()).unwrap();
    for (k, v) in [
        ("name", "Unit price"),
        ("values", "1.25,2.5,4.75,6"),
        ("categories", "Fruit,Fruit,Drink,Drink"),
        ("nameRef", "'Sheet1'!$C$1"),
        ("valuesRef", "'Sheet1'!$C$2:$C$5"),
        ("categoriesRef", "'Sheet1'!$E$2:$E$5"),
    ] {
        assert_eq!(property(&reopened, FIRST, k).as_deref(), Some(v), "{k}");
        assert_eq!(property(&reopened, OTHER, k), property(&source, OTHER, k));
    }
    assert_eq!(
        reopened.set(FIRST, update).unwrap().to_bytes().unwrap(),
        bytes
    );
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        before
    );
    let renamed = reopened
        .set(FIRST, props! {Key::wire("name")=>"Sales Σ"})
        .unwrap();
    assert_eq!(property(&renamed, FIRST, "nameRef"), None);
    assert_eq!(
        property(&renamed, FIRST, "name").as_deref(),
        Some("Sales Σ")
    );
}

#[test]
fn excel_chart_groups_and_uncached_series() {
    let file = open(FAMILIES);
    for (key, expected) in [
        ("values", "10,15,12,20,17"),
        ("smooth", "false"),
        ("lineWidth", "2.25"),
        ("trendline.dispEq", "false"),
    ] {
        assert_eq!(
            property(&file, FIRST, key).as_deref(),
            Some(expected),
            "{key}"
        );
    }
    let scatter = "/sheet[6]/chart[1]/series[1]";
    for (key, expected) in [
        ("scatterStyle", "marker"),
        ("marker", "circle"),
        ("trendline.dispRSqr", "true"),
    ] {
        assert_eq!(
            property(&file, scatter, key).as_deref(),
            Some(expected),
            "{key}"
        );
    }
    let bubble = "/sheet[7]/chart[1]/series[1]";
    assert!(property(&file, bubble, "bubbleSizeRef").is_some());
    assert!(property(&file, bubble, "bubbleSize").is_some());
    for props in [
        props! {Key::wire("marker")=>"square",Key::wire("markerSize")=>9,Key::wire("smooth")=>true},
        props! {Key::wire("smooth")=>true,Key::wire("markerSize")=>9,Key::wire("marker")=>"square"},
    ] {
        let edited = file.set(FIRST, props.clone()).unwrap();
        let bytes = edited.to_bytes().unwrap();
        let reopened = open_bytes(bytes.clone()).unwrap();
        for (key, expected) in [
            ("marker", "square"),
            ("markerSize", "9"),
            ("smooth", "true"),
        ] {
            assert_eq!(property(&reopened, FIRST, key).as_deref(), Some(expected));
            assert_eq!(property(&reopened, OTHER, key), property(&file, OTHER, key));
        }
        assert_eq!(
            reopened.set(FIRST, props).unwrap().to_bytes().unwrap(),
            bytes
        );
    }
}

#[test]
fn batch_reads_staged_formats_and_refuses_opaque_links_by_key() {
    let file = open("poi/test-data/spreadsheet/50939.xls");
    let path = "/sheet[2]/chart[1]/series[1]";
    let item = |props| {
        let mut item = BatchItem::new("set");
        item.path = Some(path.into());
        item.props = Some(props);
        item
    };
    let a =
        Props::from_props(props! {Key::wire("color")=>"00FF00",Key::wire("invertIfNeg")=>false})
            .unwrap();
    let b = Props::from_props(props! {Key::wire("color")=>"FF0000",Key::wire("invertIfNeg")=>true})
        .unwrap();
    let result = file
        .batch([item(b.clone()), item(a)], BatchMode::Atomic)
        .unwrap();
    assert_eq!(
        property(result.file(), path, "color").as_deref(),
        Some("00FF00")
    );
    assert_eq!(
        property(result.file(), path, "invertIfNeg").as_deref(),
        Some("false")
    );
    for (key, value, code) in [
        ("values", "Sheet9!A1:A7", Code::UnsupportedProperty),
        ("categories", "myName", Code::UnsupportedProperty),
        ("markerSize", "73", Code::InvalidValue),
        ("color", "garbage", Code::InvalidValue),
    ] {
        let bad = Props::new()
            .with(Key::wire("name"), "ignored")
            .with(Key::wire(key), value);
        let err = file
            .batch([item(b.clone()), item(bad)], BatchMode::Atomic)
            .unwrap_err();
        assert_eq!(err.code(), code);
        assert_eq!(err.item(), Some(1));
        assert_eq!(err.property_wire(), Some(key));
    }
}

#[test]
fn excel_series_keep_their_extended_and_palette_colors_in_sync() {
    let source = open(FAMILIES);
    let area = "/sheet[2]/chart[1]/series[1]";
    let edited = source
        .set(
            FIRST,
            props! {
                Key::wire("color") => "FF0000",
                Key::wire("lineDash") => "dash",
                Key::wire("lineWidth") => 2,
            },
        )
        .unwrap()
        .set(area, props! {Key::wire("color") => "FF0000"})
        .unwrap();
    let bytes = edited.to_bytes().unwrap();
    let native = litchi_xls::Package::from_bytes(&bytes).unwrap();
    for (sheet, checksum) in [(0, 0x23dc8e75), (1, 0x531c0348)] {
        let (chart, _) = native.sheet_chart_sources(sheet).unwrap().next().unwrap();
        let d = &chart.series().unwrap()[0];
        let shape = d.shapes[0].as_ref().unwrap();
        assert_eq!(shape.checksum(), checksum);
        assert!(
            std::str::from_utf8(shape.stream())
                .unwrap()
                .contains("srgbClr val=\"FF0000\"")
        );
        if sheet == 0 {
            let line = d.line.as_ref().unwrap();
            assert_eq!(
                (line.color, line.pattern, line.color_index),
                ([255, 0, 0, 0], 1, 10)
            );
        } else {
            assert_eq!(d.fill, Some([255, 0, 0]));
            assert_eq!(d.area.as_ref().unwrap().foreground, [255, 0, 0, 0]);
        }
    }
}

#[test]
#[cfg(feature = "xlsx")]
fn theme_line_agrees_with_excel_and_setting_its_palette_fallback_changes_the_stream() {
    let source = open(FAMILIES);
    let xlsx = open("microsoft-office/excel/excel-chart-families.xlsx");
    for key in ["color", "outlineColor"] {
        assert_eq!(property(&source, FIRST, key), property(&xlsx, FIRST, key));
    }
    assert_eq!(
        property(&source, FIRST, "outlineColor").as_deref(),
        Some("accent1")
    );
    let changed = source
        .set(FIRST, props! {Key::wire("color") => "008080"})
        .unwrap();
    assert_ne!(changed.to_bytes().unwrap(), source.to_bytes().unwrap());
    assert_eq!(
        property(&changed, FIRST, "outlineColor").as_deref(),
        Some("#008080")
    );
    for path in [FIRST, "/sheet[2]/chart[1]/series[1]"] {
        let assign =
            |f: &File, color: &str| f.set(path, props! {Key::wire("color") => color}).unwrap();
        let a = assign(&source, "156082");
        let b = assign(&a, "#123456");
        assert_eq!(property(&b, path, "color").as_deref(), Some("123456"));
        let back = assign(&b, "156082");
        assert_eq!(back.to_bytes().unwrap(), a.to_bytes().unwrap());
        assert_eq!(
            assign(&back, "156082").to_bytes().unwrap(),
            back.to_bytes().unwrap()
        );
    }
}

#[test]
fn scatter_inherits_markers_from_the_group_without_editing_its_defaults() {
    let source = open("poi/test-data/spreadsheet/44010-TwoCharts.xls");
    let path = "/sheet[2]/chart[1]/series[1]";
    assert_eq!(
        property(&source, path, "scatterStyle").as_deref(),
        Some("marker")
    );
    assert_eq!(
        property(&source, path, "marker").as_deref(),
        Some("diamond")
    );
    // The automatic size and color of the group are placeholders.
    for key in ["lineWidth", "markerSize", "markerColor"] {
        assert_eq!(property(&source, path, key), None, "{key}");
    }
    let error = source
        .set(path, props! {Key::wire("marker")=>"triangle"})
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
}

#[test]
fn series_assignments_coalesce_equivalent_spellings_and_name_conflicts() {
    let source = open(FAMILIES);
    let changed = source
        .set(
            FIRST,
            props! {
                Key::wire("title")=>"Wow!", Key::wire("name")=>"Wow!",
                Key::wire("color")=>"red", Key::wire("COLOR")=>"rgb(255,0,0)",
                Key::wire("marker.color")=>"#F00",Key::wire("markerColor")=>"red",
                Key::wire("lineDash")=>"dashDotDot",Key::wire("lineDash")=>"sysDashDotDot",
            },
        )
        .unwrap();
    for (k, v) in [
        ("name", "Wow!"),
        ("color", "FF0000"),
        ("markerColor", "#FF0000"),
        ("lineDash", "sysDashDotDot"),
    ] {
        assert_eq!(property(&changed, FIRST, k).as_deref(), Some(v));
    }
    let err = source
        .set(
            FIRST,
            props! {
                Key::wire("name")=>"a!b",Key::wire("color")=>"red",Key::wire("COLOR")=>"blue",
            },
        )
        .unwrap_err();
    assert_eq!(err.code(), Code::UnsupportedProperty);
    assert_eq!(err.property_wire(), Some("COLOR"));
}

#[test]
fn a_shape_stream_with_a_stale_checksum_yields_to_the_classic_line() {
    let mut bytes = open(FAMILIES).to_bytes().unwrap();
    let native = litchi_xls::Package::from_bytes(&bytes).unwrap();
    let (chart, _) = native.sheet_chart_sources(0).unwrap().next().unwrap();
    let checksum = chart.series().unwrap()[0].shapes[0]
        .as_ref()
        .unwrap()
        .checksum();
    let at = bytes
        .windows(4)
        .position(|w| w == checksum.to_le_bytes())
        .unwrap();
    bytes[at] ^= 1;
    let file = open_bytes(bytes.clone()).unwrap();
    assert_eq!(property(&file, FIRST, "color").as_deref(), Some("008080"));
    let same = file
        .set(FIRST, props! {Key::wire("color") => "008080"})
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), bytes);
    let error = file
        .set(FIRST, props! {Key::wire("color") => "red"})
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
}

#[test]
fn printed_line_formats_repair_a_differing_classic_record() {
    let mut bytes = open(FAMILIES).to_bytes().unwrap();
    let native = litchi_xls::Package::from_bytes(&bytes).unwrap();
    let (chart, _) = native.sheet_chart_sources(0).unwrap().next().unwrap();
    let series = chart.series().unwrap();
    let shape = series[0].shapes[0].as_ref().unwrap();
    let line = series[0].line.as_ref().unwrap();
    // Widen the classic line and give the stream the checksum of that line.
    let mut classic = line.color.to_vec();
    classic.extend(line.pattern.to_le_bytes());
    classic.extend(line.weight.to_le_bytes());
    classic.extend(line.flags.to_le_bytes());
    classic.extend(line.color_index.to_le_bytes());
    let checksum = |line: &[u8]| {
        litchi_core::mso_crc32::compute(&[
            line[10],
            line[4],
            line[6].wrapping_add(1),
            line[8] & 1,
            line[0],
            line[1],
            line[2],
            line[3],
        ])
    };
    assert_eq!(checksum(&classic), shape.checksum());
    let crc_at = bytes
        .windows(4)
        .position(|w| w == shape.checksum().to_le_bytes())
        .unwrap();
    let line_at = bytes[..crc_at]
        .windows(12)
        .rposition(|w| w == classic)
        .unwrap();
    assert_ne!(classic[6], 2);
    classic[6] = 2;
    bytes[line_at..line_at + 12].copy_from_slice(&classic);
    bytes[crc_at..crc_at + 4].copy_from_slice(&checksum(&classic).to_le_bytes());
    let file = open_bytes(bytes.clone()).unwrap();
    assert_eq!(property(&file, FIRST, "lineWidth").as_deref(), Some("2.25"));
    let width = props! {Key::wire("lineWidth") => 2.25};
    let written = file.set(FIRST, width.clone()).unwrap().to_bytes().unwrap();
    assert_eq!(written, open(FAMILIES).to_bytes().unwrap());
    let again = open_bytes(written.clone()).unwrap().set(FIRST, width);
    assert_eq!(again.unwrap().to_bytes().unwrap(), written);
}

#[test]
fn a_reversed_range_names_the_expected_corners() {
    let error = open(SALES)
        .set(FIRST, props! {Key::wire("values") => "Sheet1!B5:B2"})
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert!(error.to_string().contains("top-left"), "{error}");
}
