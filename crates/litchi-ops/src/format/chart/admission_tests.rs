//! Exercise the shared formatting registry through each host's actual command path.
use super::{FORMAT_PROPS, ValueType};
use crate::batch::{Options, Unsupported};
use crate::{BatchItem, Code, Key, NewNode, Props};
use litchi_core::FileFormat;

mod repeated;

pub(super) const FAMILIES: &[&str] = &[
    "column",
    "bar",
    "line",
    "area",
    "pie",
    "doughnut",
    "scatter",
    "bubble",
    "radar",
    "combo",
    "stock",
    "waterfall",
    "funnel",
    "sunburst",
    "treemap",
    "boxWhisker",
    "histogram",
    "pareto",
    "stackedColumn",
    "stackedBar",
    "stackedLine",
    "stackedArea",
    "percentStackedColumn",
    "percentStackedBar",
    "percentStackedLine",
    "percentStackedArea",
    "pie3d",
    "column3d",
    "bar3d",
    "line3d",
    "area3d",
    "stackedColumn3d",
    "stackedBar3d",
    "stackedLine3d",
    "stackedArea3d",
    "percentStackedColumn3d",
    "percentStackedBar3d",
    "percentStackedLine3d",
    "percentStackedArea3d",
];

fn sample(name: &str, ty: ValueType) -> &'static str {
    match name {
        "axisTitle" | "catTitle" => "Units",
        "title.font" | "labelFont.name" => "Georgia",
        "title.size" | "labelFont.size" => "13pt",
        "axisFont" | "labelfont" | "legendFont" => "12:112233:Georgia",
        "markerColor" | "seriesOutline" | "colors" | "axisLine" | "catAxisLine" | "valAxisLine"
        | "title.color" | "labelFont.color" | "chartFill" | "plotFill" | "chartareafill"
        | "areafill" | "chartborder" | "plotborder" | "increaseColor" | "decreaseColor"
        | "totalColor" => "114477",
        "gradient" | "gradients" => "114477-336699:45",
        "axisNumFmt" => "0.00",
        "titleLayout" => "0.1,0.2",
        "plotArea.layoutTarget" => "inner",
        "plotLayout" | "legendLayout" => "0.1,0.2,0.7,0.6",
        "title.x" | "title.y" | "legend.x" | "legend.y" | "legend.w" | "legend.h"
        | "plotArea.x" | "plotArea.y" | "plotArea.w" | "plotArea.h" => "0.2",
        "axisPosition" => "right",
        "majorTickMark" | "minorTickMark" => "out",
        "axisOrientation" => "maxMin",
        "crosses" => "max",
        "crossBetween" => "between",
        "dispUnits" => "millions",
        "tickLabelPos" => "high",
        "dataLabels" | "gridlines" | "minorGridlines" | "serlines" | "droplines" | "hilowlines"
        | "updownbars" | "secondaryAxis" => "true",
        "labelPos" => "center",
        "scatterStyle" | "radarStyle" => "marker",
        k if k.ends_with(".marker") => "circle",
        k if k.starts_with("point") && !k.ends_with(".explosion") => "114477",
        "marker" => "circle",
        "lineDash" => "dash",
        "errBars" => "percent:5",
        "trendline" => "linear",
        "seriesShadow" => "112233-4-315-2-30",
        "comboTypes" => "line,column",
        "comboSplit" | "axisMin" => "1",
        "axisMax" => "20",
        "view3d" => "20,40,30",
        "intervalClosed" => "l",
        "quartileMethod" => "inclusive",
        "parentLabelLayout" => "banner",
        "preset" => "dark",
        "colorrule" => "1:112233:445566",
        "style" | "referenceline" => "5",
        "dispBlanksAs" => "span",
        "shape" => "cone",
        "sizerepresents" => "width",
        _ => match ty {
            ValueType::Bool => "true",
            ValueType::Number | ValueType::Int => "5",
            _ => panic!("missing sample for {name}"),
        },
    }
}

#[test]
fn docx_chart_formats_apply_or_warn() {
    matrix(FileFormat::Docx, "/body/p[1]", Some(("/body", "paragraph")));
}

#[test]
fn pptx_chart_formats_apply_or_warn() {
    matrix(FileFormat::Pptx, "/slide[1]", Some(("/", "slide")));
}

#[test]
fn xlsx_chart_formats_apply_or_warn() {
    matrix(FileFormat::Xlsx, "/Sheet1", None);
}

fn matrix(format: FileFormat, parent: &str, child: Option<(&str, &str)>) {
    let options = Options::new().unsupported(Unsupported::Warn);
    let mut failures = Vec::new();
    let mut source = crate::create(format).unwrap();
    if let Some((root, kind)) = child {
        source = source
            .add(
                root,
                NewNode::wire(kind).prop(
                    Key::wire(if kind == "slide" { "layout" } else { "text" }),
                    "Blank",
                ),
            )
            .unwrap()
            .file;
    }
    for (family, key, value, other, kept) in [
        (
            "waterfall",
            "DataTable",
            "true",
            "width",
            if format == FileFormat::Xlsx {
                "4"
            } else {
                "3cm"
            },
        ),
        ("column", "Categories", "A,B", "title", "Survived"),
    ] {
        if family == "column" && format == FileFormat::Xlsx {
            continue;
        }
        let chart = source
            .add(
                parent,
                NewNode::wire("chart")
                    .prop(Key::wire("chartType"), family)
                    .prop(Key::wire("data"), "A:1,2"),
            )
            .unwrap();
        let mut item = BatchItem::new("set");
        item.path = Some(chart.path.to_string().into());
        item.props = Some(Props::from_wire([(key, value), (other, kept)]));
        let applied = chart.file.apply_with(&item, &options).unwrap();
        assert_eq!(applied.value().warnings.len(), 1);
        assert_eq!(applied.value().warnings[0].property_wire(), Some(key));
        let node = applied.file().get(chart.path.to_string().as_str()).unwrap();
        assert_eq!(
            node.view()
                .format()
                .unwrap()
                .find(|p| p.key() == other)
                .unwrap()
                .value()
                .to_string(),
            kept
        );
    }
    let mut duplicate = BatchItem::new("add");
    duplicate.parent = Some(parent.into());
    duplicate.kind = Some("chart".into());
    duplicate.props = Some(Props::from_wire([
        ("data", "A:1,2"),
        ("dataLabels", "false"),
        ("DaTaLabels", "true"),
    ]));
    assert_eq!(
        source.apply(&duplicate).unwrap_err().code(),
        Code::InvalidArgument
    );
    let kept = source.apply_with(&duplicate, &options).unwrap();
    assert!(kept.value().changed);
    assert_eq!(kept.value().warnings[0].property_wire(), Some("DaTaLabels"));
    let mut repeated = BatchItem::new("set");
    repeated.path = Some(kept.value().path.as_ref().unwrap().to_string().into());
    repeated.props = Some(Props::from_wire([
        ("dataLabels", "true"),
        ("DaTaLabels", "false"),
    ]));
    for policy in [&Options::new(), &options] {
        let edited = kept.file().apply_with(&repeated, policy);
        if format == FileFormat::Pptx {
            let error = edited.unwrap_err();
            assert_eq!(error.code(), Code::InvalidArgument);
            assert_eq!(error.property_wire(), Some("DaTaLabels"));
        } else {
            let edited = edited.unwrap();
            assert!(edited.value().warnings.is_empty());
            assert_eq!(
                edited.file().to_bytes().unwrap(),
                kept.file().to_bytes().unwrap()
            );
        }
    }

    for &family in FAMILIES {
        // Exercise every family on each host. The shared variant checks
        // need the full grouping and dimension cross product only once.
        if format != FileFormat::Xlsx
            && (family.starts_with("stacked") || family.starts_with("percentStacked"))
            && family != "stackedBar"
        {
            continue;
        }
        let data = match family {
            "stock" => "A:3,4;B:1,2;C:2,3",
            "combo" | "bubble" | "scatter" => "A:1,2;B:2,3",
            _ => "A:1,2",
        };
        let mut add = BatchItem::new("add");
        add.parent = Some(parent.into());
        add.kind = Some("chart".into());
        let base = Props::from_wire([("chartType", family), ("data", data), ("title", "Original")]);
        add.props = Some(base.clone());
        let chart = source.apply(&add).unwrap();
        let mut set = BatchItem::new("set");
        set.path = Some(chart.value().path.as_ref().unwrap().to_string().into());
        for (name, ty) in FORMAT_PROPS
            .iter()
            .map(|(_, spec)| (spec.name, spec.ty))
            .chain([
                ("axisTitle", ValueType::Text),
                ("catTitle", ValueType::Text),
            ])
        {
            let key = name.to_ascii_uppercase();
            let value = sample(name, ty);
            add.props = Some(base.clone().with(Key::wire(key.clone()), value));
            set.props =
                Some(Props::from_wire([("title", "Edited")]).with(Key::wire(key.clone()), value));
            for (verb, result) in [
                ("add", source.apply_with(&add, &options)),
                ("set", chart.file().apply_with(&set, &options)),
            ] {
                match result {
                    Ok(c)
                        if c.value().changed
                            && c.value().warnings.iter().all(|w| {
                                w.code() == Code::UnsupportedProperty
                                    && w.property_wire() == Some(key.as_str())
                            }) => {},
                    other => failures.push(format!(
                        "{format:?} {family} {verb} {name} {:?}",
                        other.map(|c| format!("{:?}", c.value().warnings))
                    )),
                }
            }
        }
    }
    assert!(
        failures.is_empty(),
        "{} failures: {failures:#?}",
        failures.len()
    );
}

#[test]
fn extended_fonts_axes_and_series_survive_multiple_edits() {
    let source = crate::create(FileFormat::Xlsx).unwrap();
    let path = "/Sheet1/chart[1]";
    let fields = [
        ("title.size", "15pt", "18pt"),
        ("title.bold", "true", "false"),
        ("title.font", "Baskerville", "Georgia"),
        ("title.color", "113355", "DDCCBB"),
        ("axisFont", "11:334455:Calibri", "9:223344:Times"),
        ("axisNumFmt", "0.0", "$#,##0"),
        ("axisMin", "1", "2"),
        ("axisMax", "30", "40"),
        ("majorUnit", "3", "4"),
        ("axisTitle", "Cost", "Price"),
        ("catTitle", "Time", "Month"),
        ("colors", "123456,654321", "ABCDEF,FEDCBA"),
        ("gridlines", "123456:0.5", "345678:0.75"),
        ("minorGridlines", "333333:1", "999999:2"),
    ];
    for reverse in [false, true] {
        let mut item = BatchItem::new("add");
        item.parent = Some("/Sheet1".into());
        item.kind = Some("chart".into());
        let mut props = Props::from_wire([
            ("chartType", "boxWhisker"),
            ("data", "A:2,4;B:5,8"),
            ("title", "Price"),
            ("Series.Shadow", "000000-4-315-2-30"),
        ]);
        for (key, a, _) in fields {
            props = props.with(Key::wire(key), a);
        }
        let options = Options::new().unsupported(Unsupported::Warn);
        item.props = Some(props);
        let added = source.apply_with(&item, &options).unwrap();
        assert_eq!(added.value().warnings.len(), 1);
        assert_eq!(
            added.value().warnings[0].property_wire(),
            Some("Series.Shadow")
        );
        let before = added.file().to_bytes().unwrap();
        let file = crate::open_bytes(before.clone()).unwrap();
        let set = |original| {
            let mut order = fields;
            if reverse {
                order.reverse();
            }
            let mut item = BatchItem::new("set");
            item.path = Some(path.into());
            item.props = Some(Props::from_wire(
                order.map(|(key, a, b)| (key, if original { a } else { b })),
            ));
            item
        };
        let same = file.apply(set(true)).unwrap();
        assert!(!same.value().changed);
        assert_eq!(same.file().to_bytes().unwrap(), before);
        let changed = file.apply(set(false)).unwrap();
        assert!(changed.value().changed);
        assert_eq!(
            changed
                .patch()
                .inverse()
                .apply(changed.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            before
        );
        let back = file.batch_with([set(false), set(true)], &options).unwrap();
        let read = crate::open_bytes(back.file().to_bytes().unwrap()).unwrap();
        assert!(!read.apply(set(true)).unwrap().value().changed);
        for (name, expected) in [
            ("title.font", "Baskerville"),
            ("axisNumFmt", "0.0"),
            ("axisFont", "11:334455:Calibri"),
            ("colors", "123456,654321"),
        ] {
            let actual = read
                .get(path)
                .unwrap()
                .view()
                .format()
                .unwrap()
                .find(|p| p.key() == name)
                .unwrap()
                .value()
                .to_string();
            assert_eq!(actual, expected, "{name}");
        }
    }
}

#[test]
fn warning_retries_drop_only_the_key_that_needs_a_rebuild() {
    let file = crate::create(FileFormat::Xlsx).unwrap();
    for (family, paint, key, value, kept, other) in [
        ("column", false, "axisMIN", "0", "chartType", "pie"),
        (
            "boxWhisker",
            false,
            "VTitle",
            "Cost",
            "chartType",
            "sunburst",
        ),
        ("column", true, "oVerlap", "25", "title.bold", "true"),
        ("line3d", false, "Smooth", "true", "title", "Next"),
    ] {
        let mut chart = NewNode::wire("chart")
            .prop(Key::wire("chartType"), family)
            .prop(Key::wire("data"), "A:1,2")
            .prop(Key::wire("title"), "Old");
        if paint {
            chart = chart.prop(Key::wire("chartFill"), "114477");
        }
        let added = file.add("/Sheet1", chart).unwrap();
        let mut set = BatchItem::new("set");
        let path = "/Sheet1/chart[1]";
        set.path = Some(path.into());
        for fields in [[(key, value), (kept, other)], [(kept, other), (key, value)]] {
            set.props = Some(Props::from_wire(fields));
            let edit = added
                .file
                .apply_with(&set, &Options::new().unsupported(Unsupported::Warn))
                .unwrap();
            assert_eq!(edit.value().warnings.len(), 1);
            assert_eq!(edit.value().warnings[0].property_wire(), Some(key));
            let node = edit.file().get(path).unwrap();
            let got = node
                .view()
                .format()
                .unwrap()
                .find(|p| p.key() == kept)
                .unwrap()
                .value()
                .to_string();
            assert_eq!(got, other);
        }
    }
}
