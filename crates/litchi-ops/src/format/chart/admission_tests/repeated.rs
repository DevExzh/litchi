//! Compare repeated chart assignments with the last assignment alone.
use super::{BatchItem, FileFormat, Key, NewNode, Options, Props, Unsupported, sample};
use crate::capabilities::{Capabilities, Property};

fn family(key: &str) -> &'static str {
    match key {
        k if k.ends_with(".marker") => "line",
        k if k.ends_with(".explosion") => "pie",
        "markerColor" | "showMarker" | "smooth" | "marker" | "markerSize" | "showMarkers"
        | "droplines" | "hilowlines" | "updownbars" | "lineWidth" => "line",
        "secondaryAxis" | "comboSplit" | "comboTypes" => "combo",
        "holeSize" => "doughnut",
        "firstSliceAngle" | "explosion" | "leaderlines" => "pie",
        "scatterStyle" => "scatter",
        "radarStyle" => "radar",
        "increaseColor" | "decreaseColor" | "totalColor" => "waterfall",
        "binCount" | "binSize" | "intervalClosed" | "overflowBin" | "underflowBin" => "histogram",
        "quartileMethod" => "boxWhisker",
        "parentLabelLayout" => "treemap",
        "view3d.perspective" | "view3d.rotateX" | "view3d.rotateY" | "gapdepth" | "shape" => {
            "column3d"
        },
        "bubbleScale" | "sizerepresents" | "shownegbubbles" => "bubble",
        _ => "column",
    }
}

fn values(format: FileFormat, prop: &Property) -> (&'static str, &'static str) {
    let key = prop.name();
    let last = match key {
        "chartType" => "line",
        "title" => "Final",
        "legend" => "top",
        "categories" => "Mar,Apr",
        "data" => "New:5,6",
        "anchor" => "B4:H11",
        "width" | "height" if format == FileFormat::Docx => "5cm",
        k if k.ends_with(".marker") => "none",
        "marker" => "none",
        k if k.starts_with("series") && k.as_bytes()[6].is_ascii_digit() => {
            match k.split_once('.') {
                Some((_, "name")) => "Final",
                Some((_, "color")) => "114477",
                Some((_, "values")) => "5,6",
                _ => "New:5,6",
            }
        },
        _ => sample(key, prop.value_type()),
    };
    let first = match last {
        "1:112233:445566" => "2:FF0000:0000FF",
        "line" => "bar",
        "0.1,0.2,0.7,0.6" => "0.1,0.2,0.4,0.4",
        "0.2" => "0.1",
        "0.1,0.2" => "0.3,0.4",
        "Final" | "Units" => "First",
        "top" => "left",
        "Mar,Apr" => "May,Jun",
        "New:5,6" => "Old:3,4",
        "B4:H11" => "D2:J18",
        "5cm" => "4cm",
        "none" => "circle",
        "114477" => "337799",
        "5,6" => "3,4",
        "Georgia" => "Arial",
        "13pt" => "10pt",
        "12:112233:Georgia" => "9:334455:Arial",
        "114477-336699:45" => "224466-668800:90",
        "0.00" => "0.0",
        "right" => "left",
        "out" => "in",
        "maxMin" => "minMax",
        "max" => "min",
        "between" => "midCat",
        "millions" => "thousands",
        "high" => "low",
        "true" => "false",
        "center" => "insideEnd",
        "marker" if key == "radarStyle" => "standard",
        "marker" => "line",
        "dash" => "dot",
        "percent:5" => "percent:4",
        "linear" => "exp",
        "112233-4-315-2-30" => "224466-3-315-2-30",
        "line,column" => "column,line",
        "20,40,30" => "10,30,20",
        "l" => "r",
        "inclusive" => "exclusive",
        "banner" => "none",
        "dark" => "minimal",
        "span" => "gap",
        "cone" => "box",
        "width" => "area",
        "1" | "5" | "20" => "4",
        _ => panic!("missing alternative for {key}"),
    };
    (first, last)
}

#[test]
fn repeated_chart_values_follow_the_property_contract() {
    for (format, parent) in [
        (FileFormat::Docx, "/body/p[1]"),
        (FileFormat::Xlsx, "/Sheet1"),
    ] {
        let mut file = crate::create(format).unwrap();
        if format == FileFormat::Docx {
            file = file
                .add(
                    "/body",
                    NewNode::wire("paragraph").prop(Key::wire("text"), "Test"),
                )
                .unwrap()
                .file;
        }
        let chart = Capabilities::of(format).element_named("chart").unwrap();
        for prop in chart.properties().filter(Property::set) {
            let key = prop.name();
            let kind = family(key);
            let data = if key.starts_with("point") {
                "A:1,2,3,4,5,6".to_owned()
            } else if key.starts_with("series") && key.as_bytes()[6].is_ascii_digit() {
                (1..=20)
                    .map(|n| format!("S{n}:1,2"))
                    .collect::<Vec<_>>()
                    .join(";")
            } else {
                match kind {
                    "combo" | "line" => "A:1,2;B:3,4",
                    "waterfall" => "A:2,-1,3",
                    _ => "A:1,2",
                }
                .to_owned()
            };
            let mut node = NewNode::wire("chart")
                .prop(Key::wire("chartType"), kind)
                .prop(Key::wire("title"), "Original")
                .prop(Key::wire("data"), data);
            if matches!(key, "plotArea.x" | "plotArea.y") {
                node = node.prop(Key::wire("plotLayout"), "0.1,0.1,0.8,0.8");
            }
            if key == "leaderlines" {
                node = node.prop(Key::wire("dataLabels"), "true");
            }
            if key == "categories" {
                node = node.prop(Key::wire("categories"), "Jan,Feb");
            }
            let added = file.add(parent, node).unwrap();
            let (first, last) = values(format, &prop);
            let mut set = BatchItem::new("set");
            set.path = Some(added.path.to_string().into());
            set.props = Some(Props::from_wire([(key, last)]));
            let expected = added
                .file
                .apply(&set)
                .unwrap_or_else(|e| panic!("{format:?} {key}={last}: {e}"));
            assert!(expected.value().warnings.is_empty(), "{format:?} {key}");
            let bytes = expected.file().to_bytes().unwrap();
            let uppercase = key.to_ascii_uppercase();
            for earlier in [first, last] {
                for spelling in [key, uppercase.as_str()] {
                    set.props = Some(Props::from_wire([(key, earlier), (spelling, last)]));
                    for options in [
                        Options::new(),
                        Options::new().unsupported(Unsupported::Warn),
                    ] {
                        let result = added.file.apply_with(&set, &options);
                        if matches!(key, "preset" | "referenceline" | "colorrule")
                            || super::super::layout::is_layout_key(key)
                            || key.starts_with("point")
                            || key.ends_with(".marker")
                        {
                            let error = result.unwrap_err();
                            assert_eq!(error.code(), crate::Code::InvalidArgument);
                            assert_eq!(error.property_wire(), Some(spelling));
                            continue;
                        }
                        let got = result.unwrap_or_else(|e| {
                            panic!("{format:?} {key}={earlier} {spelling}={last}: {e}")
                        });
                        assert!(got.value().warnings.is_empty(), "{format:?} {key}");
                        assert!(
                            got.file().to_bytes().unwrap() == bytes,
                            "{format:?} {key}={earlier} {spelling}={last}"
                        );
                    }
                }
            }
        }
    }
}
