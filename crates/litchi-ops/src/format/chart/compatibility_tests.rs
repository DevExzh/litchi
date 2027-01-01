//! Chart defaults, existing Office content and command diagnostics.
use crate::batch::{Options, Unsupported};
use crate::{BatchItem, Code, Key, NewNode, Props};
use litchi_core::FileFormat;

const CHART: &str = "/Sheet1/chart[1]";

fn chart(family: &'static str) -> NewNode<'static> {
    NewNode::wire("chart")
        .prop(Key::wire("chartType"), family)
        .prop(Key::wire("data"), "A:1,2,3")
}

fn set(props: Props<'static>) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(CHART.into());
    item.props = Some(props);
    item
}

#[test]
fn unsupported_edits_of_excel_charts_keep_the_part_and_move_the_frame() {
    use litchi_opc::{OpcPackage, PackURI};
    let bytes = include_bytes!(
        "../../../../../test-data/libreoffice-core/chart2/qa/extras/data/xlsx/boxWhisker.xlsx"
    );
    let file = crate::open_bytes(bytes.to_vec()).unwrap();
    let part = |bytes: &[u8]| {
        let p = OpcPackage::from_bytes(bytes, Default::default()).unwrap();
        p.get_part(&PackURI::new("/xl/charts/chartEx1.xml").unwrap())
            .unwrap()
            .blob()
            .to_vec()
    };
    let original = part(bytes);
    let paint = set(Props::from_wire([
        ("chartFill", "AABBCC"),
        ("plotArea.border", "114477:1.5"),
        ("title.size", "20pt"),
        ("title.font", "Cambria"),
    ]));
    let painted = file.apply(&paint).unwrap();
    let saved = painted.file().to_bytes().unwrap();
    let xml = String::from_utf8(part(&saved)).unwrap();
    assert!(xml.contains(r#"sz="2000""#));
    assert!(xml.contains(r#"typeface="Cambria" panose="#));
    let before = std::str::from_utf8(&original).unwrap();
    assert!(xml.contains("<cx:plotAreaRegion><cx:plotSurface><cx:spPr>"));
    for (start, end) in [
        ("<cx:chartData>", "</cx:chartData>"),
        ("<cx:series ", "</cx:plotAreaRegion>"),
    ] {
        assert!(xml.contains(&before[before.find(start).unwrap()..before.find(end).unwrap()]));
    }
    let reopened = crate::open_bytes(saved.clone()).unwrap();
    assert_eq!(
        reopened.apply(&paint).unwrap().file().to_bytes().unwrap(),
        saved
    );
    let warn = Options::new().unsupported(Unsupported::Warn);
    let bad = set(Props::from_wire([("gapWidth", "900"), ("x", "2")]));
    let error = file.apply_with(bad, &warn).unwrap_err();
    assert_eq!(
        (error.code(), error.property_wire()),
        (Code::InvalidValue, Some("gapWidth"))
    );
    for (name, value) in [
        ("AXISfont", "12:112233:Arial"),
        ("axisMin", "1"),
        ("VTitle", "USD"),
        ("catTitle", "Week"),
        ("title", "New"),
        ("legend", "top"),
    ] {
        let item = set(Props::from_wire([(name, value), ("x", "2")]));
        let edit = file.apply_with(&item, &warn).unwrap();
        assert!(edit.value().warnings.is_empty());
        assert_ne!(part(&edit.file().to_bytes().unwrap()), original);
        assert_eq!(
            edit.patch()
                .inverse()
                .apply(edit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
        assert!(!edit.file().apply(&item).unwrap().value().changed);
    }
    for (name, value) in [
        ("style.preSET", "corporate"),
        ("colors", "FF0000"),
        ("gapWidth", "20"),
        ("dataLabels", "true"),
    ] {
        let item = set(Props::from_wire([(name, value), ("x", "2")]));
        let error = file.apply(&item).unwrap_err();
        assert_eq!(
            (error.code(), error.property_wire()),
            (Code::UnsupportedProperty, Some(name)),
            "{error}"
        );
        let changed = file.apply_with(&item, &warn).unwrap();
        assert!(changed.value().changed);
        assert_eq!(changed.value().warnings[0].property_wire(), Some(name));
        assert_eq!(part(&changed.file().to_bytes().unwrap()), original);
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
    }
}

#[test]
fn absent_features_are_already_off() {
    let file = crate::create(FileFormat::Xlsx).unwrap();
    for family in ["column", "funnel", "sunburst", "treemap", "waterfall"] {
        let added = file.add("/Sheet1", chart(family)).unwrap().file;
        let mut fields = vec![
            ("showMarkers", "false"),
            ("marker", "none"),
            ("smooth", "false"),
        ];
        if family != "column" {
            fields.push(("varyColors", "false"));
        }
        if !matches!(family, "column" | "waterfall") {
            fields.extend([("gridlines", "none"), ("minorGridlines", "none")]);
        }
        let props = Props::from_wire(fields);
        let off = file
            .add("/Sheet1", chart(family).with_props(props.clone()).unwrap())
            .unwrap();
        assert_eq!(
            off.file.to_bytes().unwrap(),
            added.to_bytes().unwrap(),
            "{family}"
        );
        let edit = added.apply(set(props)).unwrap();
        assert!(!edit.value().changed && edit.value().warnings.is_empty());
    }
}

#[test]
fn ignored_defaults_are_named_without_leaking_to_later_commands() {
    let file = crate::create(FileFormat::Xlsx).unwrap();
    let mut add = BatchItem::new("add");
    add.parent = Some("/Sheet1".into());
    add.kind = Some("chart".into());
    let props = Props::from_wire([
        ("chartType", "pie"),
        ("data", "A:1,2"),
        ("Marker", "circle"),
        ("markerSIZE", "7"),
        ("Smooth", "true"),
        ("LINEwidth", "2"),
        ("scatterStyle", "line"),
    ]);
    add.props = Some(props);
    for options in [
        Options::new(),
        Options::new().unsupported(Unsupported::Warn),
    ] {
        let result = file.apply_with(&add, &options).unwrap();
        let keys: Vec<_> = result
            .value()
            .warnings
            .iter()
            .map(|w| w.property_wire().unwrap())
            .collect();
        assert_eq!(
            keys,
            [
                "Marker",
                "markerSIZE",
                "Smooth",
                "LINEwidth",
                "scatterStyle"
            ]
        );
        let next = result
            .file()
            .apply_with(set(Props::from_wire([("title", "New")])), &options)
            .unwrap();
        assert!(next.value().warnings.is_empty());
    }
}

#[test]
fn marker_conflicts_refuse_only_the_later_key_when_markers_apply() {
    let file = crate::create(FileFormat::Xlsx).unwrap();
    let line = file.add("/Sheet1", chart("line")).unwrap().file;
    let waterfall = file.add("/Sheet1", chart("waterfall")).unwrap().file;
    let warn = Options::new().unsupported(Unsupported::Warn);
    for fields in [
        [("Marker", "none"), ("SHOWMarkers", "true")],
        [("ShowMarkers", "true"), ("MARKER", "none")],
        [("Marker", "circle"), ("ShowMarkers", "false")],
        [("ShowMarkers", "false"), ("Marker", "circle")],
    ] {
        let props = Props::from_wire(fields).with(Key::wire("title"), "Kept");
        let mut add = BatchItem::new("add");
        add.kind = Some("chart".into());
        add.parent = Some("/Sheet1".into());
        add.props = Some(
            props
                .clone()
                .with(Key::wire("data"), "A:1,2")
                .with(Key::wire("TYPE"), "line"),
        );
        for (source, item) in [(&file, add), (&line, set(props.clone()))] {
            let err = source.apply(&item).unwrap_err();
            assert_eq!(err.code(), Code::UnsupportedProperty);
            assert_eq!(err.property_wire(), Some(fields[1].0));
            let edit = source.apply_with(&item, &warn).unwrap();
            assert!(edit.value().changed);
            assert_eq!(edit.value().warnings.len(), 1);
            assert_eq!(edit.value().warnings[0].property_wire(), Some(fields[1].0));
        }
        let ignored = waterfall.apply(set(props)).unwrap();
        assert!(ignored.value().changed);
        assert_eq!(ignored.value().warnings.len(), 1);
    }
}

#[test]
fn chart_colors_distinguish_css_and_office_alpha() {
    assert_eq!(
        super::argb("#12345680", "colors").unwrap(),
        super::argb("80123456", "colors").unwrap()
    );
}

#[test]
fn setting_a_reported_series_fill_preserves_foreign_chart_content() {
    use super::{ChartEdit, FormatKey, Scalar, Series, Spec, Summary, parse_variant};
    let fill = super::argb("C55A11", "colors").unwrap();
    let mut xml = Spec::new(parse_variant("funnel").unwrap())
        .with_series(Series::new("A", vec![1.0, 2.0]).with_color(fill))
        .to_xml(None)
        .unwrap();
    xml.extend_from_slice(b"<!-- retained -->");
    let summary = Summary::read(&xml).unwrap();
    let value = summary.format(FormatKey::Colors).unwrap().to_string();
    let mut edit = ChartEdit::default();
    edit.format(
        &summary,
        FormatKey::Colors,
        "colors",
        Some(Scalar::Text(&value)),
    )
    .unwrap();
    assert!(edit.apply(xml, false).unwrap().is_none());
}

#[test]
fn repeated_chart_sets_use_only_the_last_value_before_checking_conflicts() {
    let source = crate::create(FileFormat::Xlsx).unwrap();
    let column = source.add("/Sheet1", chart("column")).unwrap().file;
    let line = source.add("/Sheet1", chart("line")).unwrap().file;
    let warn = Options::new().unsupported(Unsupported::Warn);
    for (file, fields) in [
        (
            &column,
            [
                ("chartType", "pie"),
                ("showMarkers", "false"),
                ("TYPE", "line"),
            ],
        ),
        (
            &line,
            [
                ("Marker", "circle"),
                ("showMarkers", "false"),
                ("marker", "none"),
            ],
        ),
        (
            &line,
            [
                ("showMarkers", "false"),
                ("marker", "circle"),
                ("SHOWMARKERS", "true"),
            ],
        ),
    ] {
        let expected = file
            .apply(set(Props::from_wire(fields[1..].iter().copied())))
            .unwrap();
        let edit = file
            .apply_with(set(Props::from_wire(fields)), &warn)
            .unwrap();
        assert!(edit.value().warnings.is_empty());
        assert_eq!(
            edit.file().to_bytes().unwrap(),
            expected.file().to_bytes().unwrap()
        );
    }
    let repeated = set(Props::from_wire([
        ("marker", "square"),
        ("MARKER", "circle"),
    ]));
    let ignored = column.apply_with(repeated, &warn).unwrap();
    assert_eq!(ignored.value().warnings.len(), 1);
    assert_eq!(ignored.value().warnings[0].property_wire(), Some("MARKER"));
}
