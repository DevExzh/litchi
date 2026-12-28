//! Visible series paint in authored charts and charts saved by Office.
use super::{File, Key, Props, ok, prop, workbook};
use litchi_ops::NewNode;

fn xml(file: &File, part: &str) -> String {
    use litchi_opc::{OpcPackage, PackURI};
    let package = OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default()).unwrap();
    let chart = package.get_part(&PackURI::new(part).unwrap()).unwrap();
    String::from_utf8(chart.blob().to_vec()).unwrap()
}

fn open(path: &str) -> File {
    ok(litchi_ops::open(format!(
        "{}/../../test-data/{path}",
        env!("CARGO_MANIFEST_DIR")
    )))
}

const EXCEL: &str = "microsoft-office/excel/excel-chart-families.xlsx";
const FIRST: &str = "/Sheet1/chart[1]";
const CHART: &str = "/xl/charts/chart1.xml";

fn first_series(chart: &str) -> &str {
    chart
        .split_once("<c:ser>")
        .unwrap()
        .1
        .split_once("</c:ser>")
        .unwrap()
        .0
}

#[test]
fn series_color_paints_the_visible_part_of_office_charts() {
    for (fixture, path, part, marker) in [
        (
            "ooxml/pptx/scatter-chart.pptx",
            "/slide[1]/chart[1]",
            "/ppt/charts/chart1.xml",
            true,
        ),
        (EXCEL, "/sheet[6]/chart[1]", "/xl/charts/chart6.xml", true),
        (
            EXCEL,
            "/sheet[12]/chart[1]",
            "/xl/charts/chart11.xml",
            false,
        ),
    ] {
        let file = open(fixture);
        let target = format!("{path}/series[1]");
        let props = Props::from_wire([("color", "123456")]);
        let edited = ok(file.set(&target, &props));
        let source = xml(&edited, part);
        let series = first_series(&source);
        assert!(series.contains("<a:noFill/>"), "{path}");
        let shape = if marker {
            series.split_once("<c:marker>").unwrap().1
        } else {
            series
        };
        assert!(
            shape.contains(r#"<a:solidFill><a:srgbClr val="123456""#),
            "{path}"
        );
        assert_eq!(
            prop(&edited, &target, "color").as_deref(),
            Some("123456"),
            "{target}"
        );
        if marker {
            assert_eq!(
                prop(&edited, &target, "markerColor").as_deref(),
                Some("#123456")
            );
        }
        assert!(ok(edited.set(&target, &props)).to_bytes().unwrap() == edited.to_bytes().unwrap());
    }
}

fn chart(kind: &'static str) -> NewNode<'static> {
    NewNode::wire("chart")
        .prop(Key::wire("chartType"), kind)
        .prop(Key::wire("data"), "A:1,2,3;B:4,5,6")
        .prop(Key::wire("categories"), "1,2,3")
}

#[test]
fn preset_respects_marker_only_scatter_and_three_dimensional_bands() {
    for kind in ["line3d", "scatter"] {
        let mut node = chart(kind);
        if kind == "scatter" {
            node = node.prop(Key::wire("scatterStyle"), "marker");
        }
        let f = ok(workbook().add("/Sheet1", node.prop(Key::wire("preset"), "dark"))).file;
        let source = xml(&f, CHART);
        let s = first_series(&source);
        if kind == "scatter" {
            assert!(s.contains("<a:noFill/>"), "{s}");
        } else {
            assert!(!s.contains("<a:ln"), "{s}");
        }
    }
}

#[test]
fn preset_colors_each_doughnut_ring_by_slice() {
    for add in [false, true] {
        let mut node = chart("doughnut");
        if add {
            node = node.prop(Key::wire("preset"), "colorful");
        }
        let mut f = ok(workbook().add("/Sheet1", node)).file;
        let fields = Props::from_wire([("preset", "colorful")]);
        if !add {
            f = ok(f.set(FIRST, &fields));
        }
        let source = xml(&f, CHART);
        let mut rings = Vec::new();
        for series in source.split("<c:ser>").skip(1) {
            let s = series.split_once("</c:ser>").unwrap().0;
            assert_eq!(s.matches("<c:dPt>").count(), 3);
            assert!(!s.split_once("<c:dPt>").unwrap().0.contains("<c:spPr"));
            let colors: Vec<_> = s
                .split(r#"<a:srgbClr val=""#)
                .skip(1)
                .map(|v| &v[..6])
                .collect();
            assert_eq!(colors.len(), 3);
            assert_ne!(colors[0], colors[1]);
            rings.push(colors);
        }
        assert_eq!(rings.len(), 2);
        assert_eq!(rings[0], rings[1]);
        assert!(ok(f.set(FIRST, &fields)).to_bytes().unwrap() == f.to_bytes().unwrap());
    }
}

#[test]
fn preset_markers_follow_series_unless_explicit() {
    for kind in ["line", "scatter", "radar"] {
        for add in [true, false] {
            let mut node = chart(kind).prop(Key::wire("marker"), "circle");
            if add {
                node = node.prop(Key::wire("preset"), "dark");
            }
            let mut f = ok(workbook().add("/Sheet1", node)).file;
            if !add {
                f = ok(f.set(FIRST, Props::from_wire([("preset", "dark")])));
            }
            for i in 1..=2 {
                let path = format!("{FIRST}/series[{i}]");
                let color = prop(&f, &path, "color").unwrap();
                assert_eq!(
                    prop(&f, &path, "markerColor"),
                    Some(format!("#{color}")),
                    "{kind} {add}"
                );
            }
            let f = ok(f.set(
                FIRST,
                Props::from_wire([("markerColor", "C0FFEE"), ("preset", "corporate")]),
            ));
            assert_eq!(
                prop(&f, &format!("{FIRST}/series[1]"), "markerColor").as_deref(),
                Some("#C0FFEE")
            );
        }
    }
}
