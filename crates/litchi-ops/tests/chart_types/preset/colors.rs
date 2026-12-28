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

#[test]
fn presets_replace_existing_gridline_strokes() {
    let added = ok(workbook().add(
        "/Sheet1",
        chart("column").prop(Key::wire("gridlines"), "FF0000:3"),
    ));
    let f = ok(added
        .file
        .set(FIRST, Props::from_wire([("preset", "corporate")])));
    let text = xml(&f, CHART);
    let grid = text
        .split_once("<c:majorGridlines>")
        .unwrap()
        .1
        .split_once("</c:majorGridlines>")
        .unwrap()
        .0;
    assert!(
        grid.contains(r#"val="D6DCE4""#) && grid.contains(r#"w="5080""#),
        "{grid}"
    );
}

#[test]
fn column_presets_match_officecli_assignments() {
    let base = || {
        NewNode::wire("chart")
            .prop(Key::wire("title"), "T")
            .prop(Key::wire("data"), "A:1;B:2;C:3;D:4;E:5;F:6;G:7;H:8")
    };
    for (name, props) in [
        (
            "minimal",
            "legend=bottom legendFont=9:808080 axisFont=9:808080 axisLine=none majorTickMark=none minorTickMark=none tickLabelPos=nextTo gridlines=E0E0E0:0.3 chartFill=none plotFill=none chartborder=none plotborder=none roundedCorners=false colors=4472C4,ED7D31,A5A5A5,FFC000,5B9BD5,70AD47",
        ),
        (
            "dark",
            "legend=bottom legendFont=9:CCCCCC axisFont=9:AAAAAA axisLine=555555:0.5 majorTickMark=none gridlines=404040:0.3 title.size=16 title.color=FFFFFF chartFill=1E1E1E plotFill=2D2D2D chartborder=444444:0.5 plotborder=none roundedCorners=true colors=5B9BD5,FF6B6B,51CF66,FCC419,CC5DE8,22B8CF",
        ),
        (
            "corporate",
            "legend=right legendFont=10:44546A axisFont=10:44546A axisLine=8B949E:0.5 majorTickMark=out minorTickMark=none gridlines=D6DCE4:0.4 title.bold=true title.size=14 title.color=44546A chartFill=none plotFill=none chartborder=none plotborder=D6DCE4:0.3 roundedCorners=false colors=2E75B6,44546A,4472C4,A5A5A5,5B9BD5,264478",
        ),
        (
            "magazine",
            "legend=none axisVisible=false axisLine=none majorTickMark=none gridlines=none title.bold=true title.size=20 title.color=333333 chartFill=none plotFill=none chartborder=none plotborder=none roundedCorners=false dataLabels=value labelPos=outsideEnd labelFont=11:555555 colors=E15759,4E79A7,F28E2B,76B7B2,59A14F,EDC948",
        ),
        (
            "dashboard",
            "legend=bottom legendFont=8:999999 axisFont=8:999999 axisLine=CCCCCC:0.3 majorTickMark=none gridlines=EEEEEE:0.2 title.bold=true title.size=11 title.color=555555 chartFill=none plotFill=none chartborder=E0E0E0:0.3 plotborder=none roundedCorners=true gapWidth=80 colors=4CAF50,2196F3,FF9800,9C27B0,F44336,00BCD4",
        ),
        (
            "colorful",
            "legend=bottom legendFont=10:444444 axisFont=10:666666 axisLine=none majorTickMark=none gridlines=E8E8E8:0.3 chartFill=none plotFill=none chartborder=none plotborder=none roundedCorners=true colors=FF6384,36A2EB,FFCE56,4BC0C0,9966FF,FF9F40,C9CBCF,7BC8A4",
        ),
        (
            "mono",
            "legend=bottom legendFont=9:666666 axisFont=9:666666 axisLine=999999:0.4 majorTickMark=out gridlines=E0E0E0:0.3 chartFill=none plotFill=none chartborder=none plotborder=none roundedCorners=false colors=1A3A5C,2E6B8A,4A9BBF,7BC0E0,B0D9EF,D6EBF5",
        ),
    ] {
        let mut manual = base().prop(Key::wire("minorGridlines"), "none");
        for pair in props.split_ascii_whitespace() {
            let (key, value) = pair.split_once('=').unwrap();
            manual = manual.prop(Key::wire(key), value);
        }
        let actual = ok(workbook().add("/Sheet1", base().prop(Key::wire("preset"), name))).file;
        let expected = ok(workbook().add("/Sheet1", manual)).file;
        assert_eq!(xml(&actual, CHART), xml(&expected, CHART), "{name}");
        let again = ok(actual.set(FIRST, Props::from_wire([("preset", name)])));
        assert!(
            again.to_bytes().unwrap() == actual.to_bytes().unwrap(),
            "{name}"
        );
    }
}

#[test]
fn preset_matches_marker_edges_as_well_as_fills() {
    for kind in ["line", "scatter", "radar"] {
        let mut node = chart(kind);
        if kind == "scatter" {
            node = node.prop(Key::wire("scatterStyle"), "marker");
        }
        let f = ok(workbook().add("/Sheet1", node.prop(Key::wire("preset"), "monochrome"))).file;
        let text = xml(&f, CHART);
        for (series, color) in text.split("<c:ser>").skip(1).zip(["1A3A5C", "2E6B8A"]) {
            let marker = series
                .split_once("<c:marker>")
                .unwrap()
                .1
                .split_once("</c:marker>")
                .unwrap()
                .0;
            assert_eq!(marker.matches(color).count(), 2, "{kind} {marker}");
        }
    }
}

#[test]
fn preset_reads_a_common_ring_palette_even_over_previous_series_colors() {
    let node = chart("doughnut").prop(Key::wire("colors"), "FFFFFF,000000");
    let source = ok(workbook().add("/Sheet1", node)).file;
    let result = ok(source.set(FIRST, Props::from_wire([("preset", "corporate")])));
    assert_eq!(
        prop(&result, FIRST, "colors").as_deref(),
        Some("2E75B6,44546A,4472C4")
    );
}

#[test]
fn visible_paint_preserves_explicit_outline_widths() {
    for kind in ["line3d", "scatter"] {
        let mut node = chart(kind)
            .prop(Key::wire("lineWidth"), "4")
            .prop(Key::wire("preset"), "dark");
        if kind == "scatter" {
            node = node.prop(Key::wire("scatterStyle"), "marker");
        }
        let added = ok(workbook().add("/Sheet1", node));
        let source = xml(&added.file, CHART);
        let series = first_series(&source);
        assert!(series.contains(r#"<a:ln w="50800""#), "{kind} {series}");
        if kind == "scatter" {
            assert!(series.contains("<a:noFill/>"));
        }
    }
}

#[test]
fn pie_palette_edits_only_the_chart_on_a_mixed_drawing() {
    let source = open("poi/test-data/spreadsheet/LIBRE_OFFICE-128382-0-small-media.xlsx");
    let path = "/sheet[1]/chart[1]";
    let fields = Props::from_wire([("preset", "dark")]);
    let changed = ok(source.set(path, &fields));
    let chart = xml(&changed, CHART);
    let counts: Vec<_> = chart
        .split("<c:ser>")
        .skip(1)
        .map(|s| {
            assert!(s.contains("5B9BD5"));
            s.matches("<c:dPt>").count()
        })
        .collect();
    assert_eq!(counts, [4, 1, 1, 1]);
    for part in ["/xl/drawings/drawing1.xml", "/xl/charts/chart2.xml"] {
        assert_eq!(xml(&source, part), xml(&changed, part));
    }
    assert!(ok(changed.set(path, &fields)).to_bytes().unwrap() == changed.to_bytes().unwrap());
}
