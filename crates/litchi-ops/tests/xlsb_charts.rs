//! Charts of binary workbooks. A chart is the same XML part in XLSX and
//! XLSB, so one command must give the same part, or the same refusal, in a
//! twin of either format.
#![cfg(all(feature = "xlsb", feature = "xlsx"))]

use std::collections::BTreeMap;

use litchi_core::FileFormat;
use litchi_ops::{Code, File, Key, NewNode, Props, create, open_bytes, props};

#[path = "xlsb_charts/dump.rs"]
mod dump;
#[path = "xlsb_charts/layout.rs"]
mod layout;
#[path = "xlsb_charts/package.rs"]
mod package;

type Pairs<'a> = &'a [(&'a str, &'a str)];

/// One command: `add <kind>` under a path, `set`, or `remove` for no pairs.
enum Step<'a> {
    Add(&'a str, &'a str, Pairs<'a>),
    Set(&'a str, Pairs<'a>),
    Remove(&'a str),
}
use Step::{Add, Remove, Set};

fn pairs(list: Pairs<'_>) -> Props<'static> {
    let mut props = Props::new();
    for &(key, value) in list {
        // `null` clears a property.
        if value == "null" {
            props.push(Key::wire(key.to_owned()), litchi_ops::PropValue::Null);
        } else {
            props.push(Key::wire(key.to_owned()), value.to_owned());
        }
    }
    props
}

fn run(file: &File, step: &Step<'_>) -> litchi_ops::Result<File> {
    Ok(match step {
        Add(parent, kind, list) => {
            let mut node = NewNode::wire((*kind).to_owned());
            for (key, value) in pairs(list).iter() {
                node = node.prop(key.clone().into_owned(), value.clone().into_owned());
            }
            file.add(*parent, node)?.file
        },
        Set(path, list) => file.set(*path, pairs(list))?,
        Remove(path) => file.remove(*path)?,
    })
}

fn parts(file: &File) -> BTreeMap<String, Vec<u8>> {
    let package =
        litchi_opc::OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default()).unwrap();
    package
        .iter_parts()
        .map(|part| {
            let blob = package.get_part(part.partname()).unwrap().blob();
            (part.partname().as_str().to_owned(), blob.to_vec())
        })
        .collect()
}

/// The chart and drawing parts. A new drawing of a binary workbook has a
/// line break after its XML declaration; the rest is the same.
fn drawings(file: &File) -> BTreeMap<String, String> {
    parts(file)
        .into_iter()
        .filter(|(name, _)| name.contains("/charts/") || name.contains("/drawings/"))
        .map(|(name, blob)| {
            let text = String::from_utf8(blob).unwrap();
            (name, text.replace("?>\n<xdr:", "?><xdr:"))
        })
        .collect()
}

/// A sheet with a table of sales, blank and text cells, a second sheet with
/// a name that needs quotes, and number formats.
fn book(format: FileFormat) -> File {
    let mut file = create(format).unwrap();
    for (cell, value) in [
        ("A1", "Quarter"),
        ("B1", "Sales"),
        ("C1", "Cost"),
        ("D1", "Net"),
        ("A2", "Q1"),
        ("A3", "Q2"),
        ("A4", "Q3"),
        ("A5", "Q4"),
        ("B2", "10"),
        ("B3", "20.5"),
        ("B4", "30"),
        ("B5", "40"),
        ("C2", "1"),
        ("C4", "3"),
        ("C5", "4"),
        ("D2", "9"),
        ("D3", "text"),
        ("D4", "27"),
        ("D5", "36"),
    ] {
        file = file
            .set(
                format!("/Sheet1/{cell}").as_str(),
                props! {Key::wire("value") => value},
            )
            .unwrap();
    }
    file = file
        .set(
            "/Sheet1/C2:C5",
            props! {Key::wire("numberformat") => "0.00%"},
        )
        .unwrap();
    file = file
        .add(
            "/",
            NewNode::wire("sheet").prop(Key::wire("name"), "My Data's"),
        )
        .unwrap()
        .file;
    for (cell, value) in [("A1", "7"), ("A2", "8"), ("A3", "9")] {
        file = file
            .set(
                format!("/sheet[2]/{cell}").as_str(),
                props! {Key::wire("value") => value},
            )
            .unwrap();
    }
    open_bytes(file.to_bytes().unwrap()).unwrap()
}

/// Both name the same property, unless the XLSX refusal names none.
fn same_refusal(xlsx: &litchi_ops::Error, xlsb: &litchi_ops::Error, context: &str) {
    let named = xlsx.property_wire().or(xlsb.property_wire());
    assert_eq!(
        (xlsx.code(), named),
        (xlsb.code(), xlsb.property_wire()),
        "{context}: {xlsx} / {xlsb}"
    );
}

/// Run each step on both twins and compare their parts and refusals.
/// A step that both refuse leaves them as they were.
fn twins(mut xlsx: File, mut xlsb: File, steps: &[Step<'_>]) -> (File, File) {
    for (number, step) in steps.iter().enumerate() {
        match (run(&xlsx, step), run(&xlsb, step)) {
            (Ok(x), Ok(b)) => {
                xlsx = open_bytes(x.to_bytes().unwrap()).unwrap();
                xlsb = open_bytes(b.to_bytes().unwrap()).unwrap();
                let (left, right) = (drawings(&xlsx), drawings(&xlsb));
                assert_eq!(
                    left.keys().collect::<Vec<_>>(),
                    right.keys().collect::<Vec<_>>(),
                    "step {number}"
                );
                for (name, xml) in &left {
                    assert_eq!(xml, &right[name], "step {number} {name}");
                }
            },
            (Err(x), Err(b)) => same_refusal(&x, &b, &format!("step {number}")),
            (x, b) => panic!(
                "step {number}: xlsx {:?}, xlsb {:?}",
                x.map(|_| "ok").map_err(|e| e.to_string()),
                b.map(|_| "ok").map_err(|e| e.to_string())
            ),
        }
    }
    (xlsx, xlsb)
}

fn both() -> (File, File) {
    (book(FileFormat::Xlsx), book(FileFormat::Xlsb))
}

const DATA: (&str, &str) = ("data", "A:1,2,3;B:4,5,6");

#[test]
fn every_chart_type_is_the_same_part() {
    let types = [
        "column",
        "bar",
        "line",
        "area",
        "pie",
        "doughnut",
        "radar",
        "scatter",
        "bubble",
        "stock",
        "combo",
        "columnstacked",
        "columnpercentstacked",
        "barstacked",
        "linestacked",
        "areastacked",
        "column3d",
        "bar3d",
        "line3d",
        "area3d",
        "pie3d",
        "surface",
        "ofpie",
        "waterfall",
        "funnel",
        "treemap",
        "sunburst",
        "histogram",
        "pareto",
        "boxwhisker",
        "nosuch",
    ];
    let (mut xlsx, mut xlsb) = both();
    let mut added = 0;
    for kind in types {
        let list = [("chartType", kind), DATA, ("title", kind)];
        let step = [Add("/Sheet1", "chart", &list)];
        (xlsx, xlsb) = twins(xlsx, xlsb, &step);
        added += usize::from(kind != "nosuch" && run(&xlsb, &step[0]).is_ok());
    }
    assert!(added > 21, "{added} families were added");
    let count = |file: &File| file.query("chart").unwrap().count();
    assert_eq!(count(&xlsx), count(&xlsb));
}

#[test]
fn cell_ranges_are_read_and_cached_alike() {
    let (x, b) = both();
    let series = [
        ("series1.name", "S"),
        ("series1.values", "Sheet1!B2:B5"),
        ("series2.name", "T"),
        ("series2.values", "'My Data''s'!$A$1:$A$3"),
        ("legend", "bottom"),
    ];
    twins(
        x,
        b,
        &[
            Add("/Sheet1", "chart", &[("dataRange", "A1:C5")]),
            Add(
                "/sheet[2]",
                "chart",
                &[("dataRange", "sheet1!$A$1:$D$5"), ("chartType", "bar")],
            ),
            Add("/Sheet1", "chart", &series),
            Add(
                "/Sheet1",
                "chart",
                &[("dataRange", "A1:C5"), ("chartType", "scatter")],
            ),
            Add(
                "/Sheet1",
                "chart",
                &[("dataRange", "A1:C5"), ("chartType", "funnel")],
            ),
            Add("/Sheet1", "chart", &[("dataRange", "A1:C5"), DATA]),
            Add("/Sheet1", "chart", &[("dataRange", "Nowhere!A1:C5")]),
            Add("/Sheet1", "chart", &[("dataRange", "A1:A5")]),
            Add("/Sheet1", "chart", &[("series1.values", "D2:D5")]),
            Add("/Sheet1", "chart", &[("series1.values", "A2:B5")]),
            Add("/Sheet1", "chart", &[]),
            Set(
                "/Sheet1/chart[1]/series[1]",
                &[("values", "D4:D5"), ("categories", "A4:A5")],
            ),
            Set("/Sheet1/chart[1]/series[2]", &[("values", "C2:C5")]),
            Set("/Sheet1/chart[1]/series[2]", &[("values", "D2:D5")]),
            Add(
                "/Sheet1/chart[1]",
                "series",
                &[("name", "New"), ("values", "Sheet1!B2:B5")],
            ),
            Add(
                "/Sheet1/chart[1]",
                "series",
                &[("name", "In"), ("values", "5,6,7,8"), ("color", "FF0000")],
            ),
            Add(
                "/Sheet1/chart[4]",
                "series",
                &[("name", "Pts"), ("values", "5,6,7,8")],
            ),
            Add("/Sheet1/chart[1]", "series", &[("name", "None")]),
            Remove("/Sheet1/chart[1]/series[2]"),
        ],
    );
}

/// Every key that a chart, a series or an axis can set. `transparency` is
/// not here: it names a theme color when the workbook has a theme, and only
/// the new binary workbook has one.
const CHART_SETS: Pairs<'_> = &[
    ("title", "New <title>"),
    ("title", "null"),
    ("legend", "top"),
    ("legend", "none"),
    ("categories", "x,y,z"),
    ("catTitle", "Months"),
    ("axisTitle", "Money"),
    ("vtitle", "V"),
    ("catTitle", "null"),
    ("chartType", "bar"),
    ("type", "line"),
    ("data", "Z:9,8,7"),
    ("series1", "One:3,2,1"),
    ("series2.name", "Two"),
    ("series1.values", "6,6,6"),
    ("series2.color", "00FF00"),
    ("series9.name", "No"),
    ("colors", "FF0000,00FF00"),
    ("dataLabels", "value"),
    ("labelPos", "top"),
    ("varyColors", "true"),
    ("gapWidth", "80"),
    ("overlap", "10"),
    ("smooth", "true"),
    ("marker", "circle:7:DD0044"),
    ("markerSize", "9"),
    ("showMarker", "false"),
    ("lineWidth", "2"),
    ("lineDash", "dash"),
    ("trendline", "linear"),
    ("errBars", "percent:10"),
    ("seriesOutline", "002244:0.5:dot"),
    ("seriesShadow", "000000-5-45-3-50"),
    ("invertIfNeg", "true"),
    ("secondaryAxis", "2"),
    ("axisMin", "0"),
    ("axisMax", "50"),
    ("majorUnit", "10"),
    ("minorUnit", "5"),
    ("gridlines", "CCCCCC:0.5"),
    ("gridlines", "none"),
    ("minorGridlines", "true"),
    ("catAxisVisible", "false"),
    ("valAxisVisible", "false"),
    ("axisVisible", "true"),
    ("axisLine", "FF0000:1"),
    ("catAxisLine", "none"),
    ("valAxisLine", "0000FF:2"),
    ("axisPosition", "top"),
    ("majorTickMark", "in"),
    ("minorTickMark", "out"),
    ("tickLabelPos", "low"),
    ("crosses", "max"),
    ("crossesAt", "3"),
    ("crossBetween", "midCat"),
    ("logBase", "10"),
    ("axisFont", "10:FF0000:Arial"),
    ("axisNumFmt", "0.0"),
    ("axisOrientation", "maxMin"),
    ("labelRotation", "45"),
    ("labelOffset", "50"),
    ("tickLabelSkip", "2"),
    ("dispUnits", "thousands"),
    ("title.bold", "true"),
    ("title.color", "FF0000"),
    ("title.font", "Arial"),
    ("title.size", "20"),
    ("title.overlay", "true"),
    ("legendFont", "9:00FF00:Arial"),
    ("labelFont", "9:00FF00:Arial"),
    ("chartFill", "FFEEDD"),
    ("plotFill", "EEEEEE"),
    ("chartBorder", "000000:1"),
    ("gradient", "FF0000-0000FF"),
    ("style", "5"),
    ("roundedCorners", "true"),
    ("dispBlanksAs", "span"),
    ("plotvisonly", "false"),
    ("dataTable", "true"),
    ("droplines", "true"),
    ("hilowlines", "true"),
    ("updownbars", "150:00AA00:FF0000"),
    ("holeSize", "40"),
    ("firstSliceAngle", "90"),
    ("explosion", "5"),
    ("view3d", "10,20,30"),
    ("radarStyle", "filled"),
    ("scatterStyle", "smooth"),
    ("binCount", "4"),
    ("x", "4"),
    ("y", "5"),
    ("width", "6"),
    ("height", "7"),
    ("width", "0"),
    ("x", "16384"),
    ("anchor", "D2:J18"),
    ("anchor", "XFD1048576"),
    ("anchor", "nowhere"),
    ("dataRange", "A1:B2"),
    ("name", "N"),
    ("nosuchkey", "1"),
    ("seriesCount", "2"),
];
const SERIES_SETS: Pairs<'_> = &[
    ("name", "Renamed"),
    ("values", "1,2"),
    ("values", "3,4,5"),
    ("categories", "p,q,r"),
    ("color", "123456"),
    ("marker", "square"),
    ("markerSize", "8"),
    ("markerColor", "20AFFF"),
    ("smooth", "true"),
    ("lineWidth", "1.5"),
    ("lineDash", "dot"),
    ("lineDash", "longDash"),
    ("trendline", "poly:2"),
    ("errBars", "stdDev:1"),
    ("invertIfNeg", "true"),
    ("bubbleSize", "1,2,3"),
    ("nosuchkey", "1"),
    ("markerSize", "99"),
];
const AXIS_SETS: Pairs<'_> = &[
    ("title", "Axis"),
    ("title", "null"),
    ("visible", "false"),
    ("majorGridlines", "true"),
    ("minorGridlines", "true"),
    ("majorGridlines", "false"),
    ("majorUnit", "4"),
    ("minorUnit", "2"),
    ("format", "0.0"),
    ("labelRotation", "-45"),
    ("dispUnits", "thousands"),
    ("axisFont", "Calibri"),
    ("logBase", "10"),
    ("role", "value"),
    ("nosuchkey", "1"),
    ("minorTickMark", "cross"),
    ("axisLine", "FF0000"),
    ("majorUnit", "0"),
];

#[test]
fn every_set_gives_the_same_part_or_the_same_refusal() {
    for kind in [
        "column",
        "line",
        "pie",
        "scatter",
        "bubble",
        "waterfall",
        "histogram",
    ] {
        let (x, b) = both();
        let (x, b) = twins(
            x,
            b,
            &[Add(
                "/Sheet1",
                "chart",
                &[("chartType", kind), DATA, ("title", "T")],
            )],
        );
        for (path, list) in [
            ("/Sheet1/chart[1]", CHART_SETS),
            ("/Sheet1/chart[1]/series[1]", SERIES_SETS),
            ("/Sheet1/chart[1]/axis[1]", AXIS_SETS),
            ("/Sheet1/chart[1]/axis[2]", AXIS_SETS),
        ] {
            if kind == "pie" && path.contains("axis") {
                continue;
            }
            for pair in list {
                let left = run(&x, &Set(path, &[*pair]));
                let right = run(&b, &Set(path, &[*pair]));
                match (left, right) {
                    (Ok(l), Ok(r)) => {
                        assert_eq!(drawings(&l), drawings(&r), "{kind} {path} {pair:?}");
                    },
                    (Err(l), Err(r)) => same_refusal(&l, &r, &format!("{kind} {path} {pair:?}")),
                    (l, r) => panic!(
                        "{kind} {path} {pair:?}: {:?} {:?}",
                        l.map(|_| "ok").map_err(|e| e.to_string()),
                        r.map(|_| "ok").map_err(|e| e.to_string())
                    ),
                }
            }
        }
    }
}

#[test]
fn text_that_xml_cannot_hold_is_refused_by_its_key() {
    let (x, b) = both();
    let (x, b) = twins(x, b, &[Add("/Sheet1", "chart", &[DATA])]);
    let steps = [
        Add("/Sheet1", "chart", &[DATA, ("title", "a\u{1}")][..]),
        Add(
            "/Sheet1/chart[1]",
            "series",
            &[("values", "1"), ("name", "a\0")],
        ),
        Set("/Sheet1/chart[1]", &[("Title", "a\u{ffff}")]),
        Set("/Sheet1/chart[1]/series[1]", &[("name", "a\u{1}")]),
        Set("/Sheet1/chart[1]/axis[1]", &[("title", "a\u{1}")]),
    ];
    for (step, key) in steps
        .iter()
        .zip(["title", "name", "Title", "name", "title"])
    {
        for file in [&x, &b] {
            let error = run(file, step).unwrap_err();
            assert_eq!(error.code(), Code::InvalidValue);
            assert_eq!(error.property_wire(), Some(key));
        }
    }
}

#[test]
fn several_keys_in_one_set_agree() {
    let (x, b) = both();
    twins(
        x,
        b,
        &[
            Add("/Sheet1", "chart", &[("chartType", "line"), DATA]),
            Set(
                "/Sheet1/chart[1]",
                &[
                    ("title", "T"),
                    ("x", "3"),
                    ("legend", "left"),
                    ("axisMin", "1"),
                    ("marker", "circle"),
                ],
            ),
            Set("/Sheet1/chart[1]", &[("title", "A"), ("title", "B")]),
            Set(
                "/Sheet1/chart[1]/series[2]",
                &[
                    ("name", "N"),
                    ("smooth", "true"),
                    ("values", "Sheet1!B2:B4"),
                ],
            ),
            Set(
                "/Sheet1/chart[1]/axis[@role=value]",
                &[
                    ("min", "0"),
                    ("max", "9"),
                    ("majorUnit", "3"),
                    ("title", "V"),
                ],
            ),
            Set(
                "/Sheet1/chart[1]/axis[@role=value]",
                &[("min", "10"), ("max", "9")],
            ),
            Set(
                "/Sheet1/chart[1]",
                &[
                    ("chartType", "column"),
                    ("gapWidth", "33"),
                    ("data", "Q:1,2"),
                ],
            ),
            Set("/Sheet1/chart[1]", &[("title", "Z"), ("nosuchkey", "1")]),
        ],
    );
}
