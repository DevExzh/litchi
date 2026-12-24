//! Chart series properties use one vocabulary across XML hosts.
#![cfg(all(feature = "docx", feature = "xlsx", feature = "pptx"))]
use litchi_core::FileFormat;
use litchi_ops::{File, Key, NewNode, create, open_bytes, props};

fn hosts() -> [(File, &'static str); 3] {
    [
        (
            create(FileFormat::Docx)
                .unwrap()
                .add(
                    "/body",
                    NewNode::wire("paragraph").prop(Key::wire("text"), "Chart"),
                )
                .unwrap()
                .file,
            "/body/p[1]",
        ),
        (
            create(FileFormat::Pptx)
                .unwrap()
                .add(
                    "/",
                    NewNode::wire("slide").prop(Key::wire("layout"), "Blank"),
                )
                .unwrap()
                .file,
            "/slide[1]",
        ),
        (create(FileFormat::Xlsx).unwrap(), "/Sheet1"),
    ]
}
fn chart(kind: &'static str) -> NewNode<'static> {
    NewNode::wire("chart")
        .prop(Key::wire("chartType"), kind)
        .prop(Key::wire("categories"), "1,2,3")
        .prop(Key::wire("data"), "Sales:3,8,5;Cost:2,4,1")
}
fn check(file: &File, path: &str, key: &str, expected: &str) {
    let v = file
        .get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .map(|p| p.value().to_string());
    assert_eq!(v.as_deref(), Some(expected), "{path} {key}");
}
#[test]
fn chart_and_series_formatting_round_trip() {
    for (file, parent) in hosts() {
        let path = format!("{parent}/chart[1]");
        let first = format!("{path}/series[1]");
        let second = format!("{path}/series[2]");
        let added = file
            .add(
                parent,
                chart("line")
                    .prop(Key::wire("lineDash"), "longDash")
                    .prop(Key::wire("trendline"), "poly:2"),
            )
            .unwrap()
            .file;
        let changed = added
            .set(
                path.as_str(),
                props! {
                    Key::wire("series2") => "Costs:4,5,6",
                    Key::wire("marker") => "circle:7:DD0044",
                    Key::wire("errBars") => "percent:10",
                },
            )
            .unwrap()
            .set(
                second.as_str(),
                props! {
                    Key::wire("markerColor") => "#20AFFF",
                    Key::wire("lineWidth") => 1.5,
                    Key::wire("smooth") => true,
                },
            )
            .unwrap();
        let read = open_bytes(changed.to_bytes().unwrap()).unwrap();
        for (key, value) in [
            ("marker", "circle"),
            ("markerSize", "7"),
            ("markerColor", "#20AFFF"),
            ("lineWidth", "1.5"),
            ("lineDash", "lgDash"),
            ("smooth", "true"),
            ("errBars", "percentage"),
            ("trendline.dispEq", "false"),
            ("values", "4,5,6"),
            ("name", "Costs"),
        ] {
            check(&read, &second, key, value);
        }
        check(&read, &first, "markerColor", "#DD0044");
        check(&read, &path, "showMarker", "true");
        check(&read, &path, "trendline", "poly");
        let invalid = read
            .set(first.as_str(), props! {Key::wire("invertIfNeg")=>true})
            .unwrap_err();
        assert_eq!(invalid.code(), litchi_ops::Code::InvalidValue);
        assert!(
            read.set(first.as_str(), props! {Key::wire("markerSize")=>73})
                .is_err()
        );
    }
}
#[test]
fn series_append_and_secondary_axis() {
    for (file, parent) in hosts() {
        let path = format!("{parent}/chart[1]");
        let third = format!("{path}/series[3]");
        let added = file.add(parent, chart("column")).unwrap().file;
        let appended = added
            .add(
                path.as_str(),
                NewNode::wire("chart-series")
                    .prop(Key::wire("name"), "Net")
                    .prop(Key::wire("values"), "1,-2,3")
                    .prop(Key::wire("color"), "445566"),
            )
            .unwrap()
            .file;
        let changed = appended
            .set(
                path.as_str(),
                props! {
                    Key::wire("secondaryAxis") => "3",
                    Key::wire("seriesOutline") => "002244:0.5:dot",
                    Key::wire("series.shadow") => "000000-5-45-3-50",
                    Key::wire("transparency") => 30,
                    Key::wire("invertIfNeg") => true,
                },
            )
            .unwrap();
        let read = open_bytes(changed.to_bytes().unwrap()).unwrap();
        for (key, value) in [
            ("name", "Net"),
            ("values", "1,-2,3"),
            ("secondaryAxis", "true"),
            ("invertIfNeg", "true"),
            ("alpha", "70000"),
            ("outlineColor", "#002244"),
        ] {
            check(&read, &third, key, value);
        }
        assert!(
            read.set(third.as_str(), props! {Key::wire("marker")=>"diamond"})
                .is_err()
        );
    }
}
#[test]
fn bubble_sizes_survive_reopen() {
    for (file, parent) in hosts() {
        let path = format!("{parent}/chart[1]");
        let third = format!("{path}/series[3]");
        let added = file.add(parent, chart("bubble")).unwrap().file;
        let changed = added
            .add(
                path.as_str(),
                NewNode::wire("series")
                    .prop(Key::wire("name"), "Net")
                    .prop(Key::wire("values"), "5,4,8")
                    .prop(Key::wire("bubbleSize"), "2,4,7"),
            )
            .unwrap()
            .file;
        let read = open_bytes(changed.to_bytes().unwrap()).unwrap();
        check(&read, &third, "bubbleSize", "2,4,7");
        check(&read, &third, "x", "1,2,3");
        if parent != "/Sheet1" {
            check(&read, &third, "bubbleSizeRef", "Sheet1!$I$2:$I$4");
        }
        assert!(
            read.set(
                third.as_str(),
                props! {Key::wire("valuesRef")=>"Other!B2:B4"}
            )
            .is_err()
        );
    }
}

#[test]
fn worksheet_references_carry_matching_caches() {
    let mut file = create(FileFormat::Xlsx).unwrap();
    for (row, n) in [7, 9, 5].into_iter().enumerate() {
        file = file
            .set(
                format!("/Sheet1/A{}", row + 1).as_str(),
                props! {Key::wire("value")=>n},
            )
            .unwrap();
    }
    let path = "/Sheet1/chart[1]/series[3]";
    let file = file.add("/Sheet1", chart("bubble")).unwrap().file;
    let bubbles = |sizes| {
        NewNode::wire("series")
            .prop(Key::wire("values"), "1,2,3")
            .prop(Key::wire("bubbleSize"), sizes)
            .prop(Key::wire("bubbleSizeRef"), "Sheet1!A1:A3")
    };
    assert!(file.add("/Sheet1/chart[1]", bubbles("7,9,3")).is_err());
    let added = file.add("/Sheet1/chart[1]", bubbles("7,9,5")).unwrap().file;
    check(&added, path, "bubbleSize", "7,9,5");
    check(&added, path, "bubbleSizeRef", "Sheet1!$A$1:$A$3");
    let changed = added
        .set(
            path,
            props! {Key::wire("values")=>"Sheet1!A1:A3", Key::wire("categories")=>"Sheet1!A1:A3"},
        )
        .unwrap();
    let read = open_bytes(changed.to_bytes().unwrap()).unwrap();
    for key in ["valuesRef", "categoriesRef"] {
        check(&read, path, key, "Sheet1!$A$1:$A$3");
    }
    check(&read, path, "values", "7,9,5");
    check(&read, path, "x", "7,9,5");
}

#[test]
fn inapplicable_chart_defaults_remain_accepted() {
    for (file, parent) in hosts() {
        file.add(parent, chart("column").prop(Key::wire("marker"), "circle"))
            .unwrap();
        file.add(
            parent,
            chart("area")
                .prop(Key::wire("smooth"), true)
                .prop(Key::wire("series.shadow"), "000000-4-315-2-40")
                .prop(Key::wire("series.outline"), "333333-1")
                .prop(Key::wire("transparency"), 25),
        )
        .unwrap();
        let added = file.add(parent, chart("line")).unwrap().file;
        let path = format!("{parent}/chart[1]");
        let changed = added
            .set(path.as_str(), props! {Key::wire("scatterStyle")=>"marker"})
            .unwrap();
        assert_eq!(added.to_bytes().unwrap(), changed.to_bytes().unwrap());
    }
}

fn xml(file: &File, uri: &str) -> String {
    use litchi_opc::{OpcPackage, PackURI};
    let package = OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default()).unwrap();
    let part = package.get_part(&PackURI::new(uri).unwrap()).unwrap();
    String::from_utf8(part.blob().to_vec()).unwrap()
}

#[test]
fn implicit_colors_follow_the_host_theme() {
    let slides =
        open_bytes(include_bytes!("../../../test-data/ooxml/pptx/line-chart.pptx").to_vec())
            .unwrap();
    let before = xml(&slides, "/ppt/theme/theme1.xml");
    assert!(before.contains(r#"<a:accent1><a:srgbClr val="4F81BD"/>"#));
    let changed = slides
        .set("/slide[1]/chart[1]", props! {Key::wire("transparency")=>50})
        .unwrap();
    assert_eq!(xml(&changed, "/ppt/theme/theme1.xml"), before);
    let part = xml(&changed, "/ppt/charts/chart1.xml");
    assert!(part.contains(r#"<a:schemeClr val="accent1"><a:alpha val="50000"/>"#));
    assert!(!part.contains("4472C4"));

    let book = create(FileFormat::Xlsx)
        .unwrap()
        .add("/Sheet1", chart("line").prop(Key::wire("transparency"), 30))
        .unwrap()
        .file;
    assert!(
        xml(&book, "/xl/charts/chart1.xml")
            .contains(r#"<a:srgbClr val="4472C4"><a:alpha val="70000"/>"#)
    );
    let changed = book
        .set("/Sheet1/chart[1]", props! {Key::wire("transparency")=>50})
        .unwrap();
    assert!(
        xml(&changed, "/xl/charts/chart1.xml")
            .contains(r#"<a:srgbClr val="ED7D31"><a:alpha val="50000"/>"#)
    );
}

#[test]
fn secondary_series_share_one_axis_pair_and_can_move_back() {
    for (file, parent) in hosts() {
        let path = format!("{parent}/chart[1]");
        let source = file
            .add(
                parent,
                NewNode::wire("chart")
                    .prop(Key::wire("chartType"), "column")
                    .prop(Key::wire("data"), "A:1,2;B:3,4;C:5,6;D:7,8"),
            )
            .unwrap()
            .file;
        let mut changed = source;
        for (input, selected) in [
            ("2,series4", &[2, 4][..]),
            ("series2", &[2]),
            ("none", &[]),
            ("true", &[4]),
            ("false", &[]),
            ("1", &[1]),
            ("", &[]),
        ] {
            changed = changed
                .set(path.as_str(), props! {Key::wire("secondaryAxis")=>input})
                .unwrap();
            changed = open_bytes(changed.to_bytes().unwrap()).unwrap();
            check(&changed, &path, "chartType", "column");
            for (i, name) in ["A", "B", "C", "D"].iter().enumerate() {
                let child = format!("{path}/series[{}]", i + 1);
                check(&changed, &child, "name", name);
                check(
                    &changed,
                    &child,
                    "secondaryAxis",
                    if selected.contains(&(i + 1)) {
                        "true"
                    } else {
                        "false"
                    },
                );
            }
            let part = xml(
                &changed,
                match parent {
                    "/Sheet1" => "/xl/charts/chart1.xml",
                    "/slide[1]" => "/ppt/charts/chart1.xml",
                    _ => "/word/charts/chart1.xml",
                },
            );
            let pairs = if selected.is_empty() { 1 } else { 2 };
            for tag in ["<c:barChart>", "<c:catAx>", "<c:valAx>"] {
                assert_eq!(part.matches(tag).count(), pairs, "{input} {tag}");
            }
            if pairs == 2 {
                let axis = part
                    .split("<c:catAx>")
                    .nth(2)
                    .unwrap()
                    .split("</c:catAx>")
                    .next()
                    .unwrap();
                assert!(axis.contains(r#"<c:delete val="1"/>"#));
            }
        }
    }
}

#[test]
fn numeric_categories_and_sparse_values_retain_formats_and_indices() {
    let mut file = create(FileFormat::Xlsx).unwrap();
    for (address, value, code) in [
        ("A2", 45292.0, "yyyy-mm-dd"),
        ("A4", 45294.0, "yyyy-mm-dd"),
        ("B2", 0.25, "0%"),
        ("B4", 0.125, "0.0%"),
    ] {
        file = file
            .set(
                format!("/Sheet1/{address}").as_str(),
                props! {Key::wire("value")=>value, Key::wire("numfmt")=>code},
            )
            .unwrap();
    }
    let check_caches = |file: &File| {
        let part = xml(file, "/xl/charts/chart1.xml");
        let series = part
            .split("<c:ser>")
            .nth(1)
            .unwrap()
            .split("</c:ser>")
            .next()
            .unwrap();
        assert!(series.contains("<c:cat><c:numRef><c:f>Sheet1!$A$2:$A$4</c:f><c:numCache><c:formatCode>yyyy-mm-dd</c:formatCode>"),"{series}");
        assert!(
            series.contains("<c:formatCode>0%</c:formatCode>"),
            "{series}"
        );
        assert_eq!(series.matches(r#"<c:ptCount val="3"/>"#).count(), 2);
        assert!(!series.contains(r#"<c:pt idx="1""#));
        assert!(
            series.contains(r#"<c:pt idx="2" formatCode="0.0%"><c:v>0.125</c:v>"#),
            "{series}"
        );
    };
    let changed = file
        .add("/Sheet1", chart("column"))
        .unwrap()
        .file
        .set(
            "/Sheet1/chart[1]/series[1]",
            props! {Key::wire("values")=>"Sheet1!B2:B4",Key::wire("categories")=>"Sheet1!A2:A4"},
        )
        .unwrap();
    check_caches(&changed);
    let ranged = file
        .add(
            "/Sheet1",
            NewNode::wire("chart").prop(Key::wire("dataRange"), "Sheet1!A1:B4"),
        )
        .unwrap()
        .file;
    check_caches(&ranged);
}

#[test]
fn secondary_axes_retain_their_own_scale_when_changing_chart_type() {
    for (file, parent) in hosts() {
        let path = format!("{parent}/chart[1]");
        let value = format!("{path}/axis[@role=value]");
        let second = format!("{path}/axis[@role=value2]");
        let f = file
            .add(
                parent,
                chart("column")
                    .prop(Key::wire("secondaryAxis"), "2")
                    .prop(Key::wire("majorTickMark"), "cross")
                    .prop(Key::wire("axisMin"), 1),
            )
            .unwrap()
            .file;
        check(&f, &path, "majorTickMark", "cross");
        let f = f
            .set(
                &second,
                props! {
                    Key::wire("min")=>10,
                    Key::wire("max")=>500,
                    Key::wire("title")=>"Second",
                    Key::wire("logBase")=>10
                },
            )
            .unwrap();
        let f = f
            .set(&path, props! {Key::wire("chartType")=>"line"})
            .unwrap();
        let f = f
            .set(&path, props! {Key::wire("chartType")=>"bar"})
            .unwrap();
        let reopened = open_bytes(f.to_bytes().unwrap()).unwrap();
        check(&reopened, &path, "chartType", "bar");
        check(&reopened, &value, "min", "1");
        check(&reopened, &second, "min", "10");
        check(&reopened, &second, "max", "500");
        check(&reopened, &second, "title", "Second");
        check(&reopened, &second, "logBase", "10");
        check(
            &reopened,
            &format!("{path}/series[2]"),
            "secondaryAxis",
            "true",
        );
    }
}

#[test]
fn mixed_axis_and_series_chart_settings_publish_together() {
    for (file, parent) in hosts() {
        let path = format!("{parent}/chart[1]");
        let f = file.add(parent, chart("line")).unwrap().file;
        let f = f
            .set(
                &path,
                props! {
                    Key::wire("marker.color")=>"114477",
                    Key::wire("dash")=>"dash",
                    Key::wire("axisFont")=>"11:447711:Calibri",
                    Key::wire("axisMin")=>1,
                    Key::wire("chartFill")=>"FFEEDD",
                    Key::wire("minorUnit")=>2,
                    Key::wire("vtitle")=>"Quantity"
                },
            )
            .unwrap();
        let reopened = open_bytes(f.to_bytes().unwrap()).unwrap();
        let value = format!("{path}/axis[@role=value]");
        check(&reopened, &path, "chartFill", "#FFEEDD");
        check(&reopened, &value, "min", "1");
        check(&reopened, &value, "title", "Quantity");
        check(&reopened, &value, "axisFont", "Calibri");
        check(
            &reopened,
            &format!("{path}/series[1]"),
            "markerColor",
            "#114477",
        );
    }
}

#[test]
fn chart_properties_suggest_known_spellings_and_require_axes_for_gridlines() {
    use litchi_ops::Code;
    for (file, parent) in hosts() {
        let path = format!("{parent}/chart[1]");
        let pie = file.add(parent, chart("pie")).unwrap().file;
        for (key, target) in [("titel", "title"), ("colr", "colors")] {
            let err = pie.set(&path, props! {Key::wire(key) => "X"}).unwrap_err();
            assert_eq!(err.code(), Code::UnsupportedProperty);
            assert_eq!(
                err.suggestion(),
                Some(format!("did you mean '{target}'?").as_str())
            );
        }
        for key in ["gridlines", "minorGridlines"] {
            let off = pie.set(&path, props! {Key::wire(key) => "false"}).unwrap();
            assert_eq!(off.to_bytes().unwrap(), pie.to_bytes().unwrap());
            for value in ["true", "008844:1"] {
                let err = file
                    .add(parent, chart("pie").prop(Key::wire(key), value))
                    .unwrap_err();
                assert_eq!(err.code(), Code::UnsupportedProperty);
                assert_eq!(err.property_wire(), Some(key));
                let err = pie
                    .set(&path, props! {Key::wire(key) => value})
                    .unwrap_err();
                assert_eq!(err.code(), Code::UnsupportedProperty);
                assert_eq!(err.property_wire(), Some(key));
            }
        }
    }
}

#[test]
fn scale_and_gridline_edits_preserve_formatting_outside_the_chart_spec() {
    for (file, parent) in hosts() {
        let path = format!("{parent}/chart[1]");
        let axis = format!("{path}/axis[@role=value]");
        let added = file.add(parent, chart("column")).unwrap().file;
        let custom = added
            .set(&axis, props! {Key::wire("format")=>"0.00"})
            .unwrap();
        for source in [&added, &custom] {
            let changed = source
                .set(
                    &path,
                    props! {
                        Key::wire("axisMin")=>1, Key::wire("axisMax")=>9,
                        Key::wire("majorUnit")=>2, Key::wire("gridlines")=>"false",
                        Key::wire("minorGridlines")=>"true"
                    },
                )
                .unwrap();
            let reopened = open_bytes(changed.to_bytes().unwrap()).unwrap();
            check(&reopened, &axis, "min", "1");
            check(&reopened, &axis, "max", "9");
            check(&reopened, &axis, "majorUnit", "2");
            check(&reopened, &axis, "majorGridlines", "false");
            check(&reopened, &axis, "minorGridlines", "true");
        }
        let changed = custom.set(&path, props! {Key::wire("axisMax")=>9}).unwrap();
        check(&changed, &axis, "format", "0.00");
    }
}
