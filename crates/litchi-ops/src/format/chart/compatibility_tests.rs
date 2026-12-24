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
    let warn = Options::new().unsupported(Unsupported::Warn);
    let bad = set(Props::from_wire([("gapWidth", "900"), ("x", "2")]));
    let error = file.apply_with(bad, &warn).unwrap_err();
    assert_eq!(
        (error.code(), error.property_wire()),
        (Code::InvalidValue, Some("gapWidth"))
    );
    for (name, value) in [
        ("title.size", "20pt"),
        ("AXISfont", "12:112233:Arial"),
        ("axisMin", "1"),
        ("colors", "FF0000"),
        ("gapWidth", "20"),
        ("dataLabels", "true"),
        ("title", "New"),
        ("VTitle", "USD"),
        ("catTitle", "Week"),
        ("legend", "top"),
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
fn ignored_defaults_are_named_and_conflicting_marker_settings_fail_in_either_order() {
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
    let line = file.add("/Sheet1", chart("line")).unwrap().file;
    let waterfall = file.add("/Sheet1", chart("waterfall")).unwrap().file;
    for fields in [
        [("marker", "none"), ("showMarkers", "true")],
        [("showMarkers", "true"), ("marker", "none")],
    ] {
        let props = Props::from_wire(fields);
        assert_eq!(
            file.add("/Sheet1", chart("line").with_props(props.clone()).unwrap())
                .unwrap_err()
                .code(),
            Code::InvalidValue
        );
        let warn = Options::new().unsupported(Unsupported::Warn);
        assert_eq!(
            waterfall
                .apply_with(set(props.clone()), &warn)
                .unwrap_err()
                .code(),
            Code::InvalidValue
        );
        assert_eq!(
            line.apply(set(props)).unwrap_err().code(),
            Code::InvalidValue
        );
    }
}

#[test]
fn chart_colors_distinguish_css_and_office_alpha() {
    assert_eq!(
        super::argb("#12345680", "colors").unwrap(),
        super::argb("80123456", "colors").unwrap()
    );
}
