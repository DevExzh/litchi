//! DOCX charts, extended chart types and the chart `set` coverage,
//! through the unified API: round trips on every host, read-back of
//! formatting keys, family changes, data replacement, frame geometry, axis
//! ranges and series colors.
#![cfg(all(feature = "pptx", feature = "xlsx", feature = "docx"))]

use litchi_core::FileFormat;
use litchi_ops::{Code, File, NewNode, OpenOptions, SourceMode, props};

fn prop(file: &File, path: &str, key: &str) -> Option<String> {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|prop| prop.key() == key)
        .map(|prop| prop.value().to_string())
}

fn ok<T>(result: litchi_ops::Result<T>) -> T {
    result.unwrap_or_else(|error| panic!("{error} ({:?})", error.property_wire()))
}

fn reopen(file: &File, eager: bool) -> File {
    litchi_ops::open_bytes_with(
        file.to_bytes().unwrap(),
        &OpenOptions::new().source_mode(if eager {
            SourceMode::Eager
        } else {
            SourceMode::Auto
        }),
    )
    .unwrap()
}

fn document() -> File {
    litchi_ops::create(FileFormat::Docx)
        .unwrap()
        .add(
            "/body",
            NewNode::wire("paragraph").prop(litchi_ops::Key::wire("text"), "Sales by quarter"),
        )
        .unwrap()
        .file
        .add(
            "/body",
            NewNode::wire("paragraph").prop(litchi_ops::Key::wire("text"), ""),
        )
        .unwrap()
        .file
}

fn deck() -> File {
    litchi_ops::create(FileFormat::Pptx)
        .unwrap()
        .add(
            "/",
            NewNode::wire("slide").prop(litchi_ops::Key::wire("layout"), "Blank"),
        )
        .unwrap()
        .file
}

fn workbook() -> File {
    litchi_ops::create(FileFormat::Xlsx).unwrap()
}

fn column() -> NewNode<'static> {
    NewNode::wire("chart")
        .prop(litchi_ops::Key::wire("chartType"), "column")
        .prop(litchi_ops::Key::wire("title"), "Sales")
        .prop(litchi_ops::Key::wire("categories"), "Q1,Q2,Q3,Q4")
        .prop(
            litchi_ops::Key::wire("data"),
            "East:120,135,148,162;West:95,108,115,128",
        )
        .prop(litchi_ops::Key::wire("gapWidth"), "80")
        .prop(litchi_ops::Key::wire("catTitle"), "Quarter")
        .prop(litchi_ops::Key::wire("axisTitle"), "Units")
}

#[test]
fn pptx_chart_frame_edits_preserve_the_formatted_chart() {
    use litchi_ops::Key;
    let path = "/slide[1]/chart[1]";
    let chart = column()
        .prop(Key::wire("name"), "Revenue")
        .prop(Key::wire("chartFill"), "FFEEDD");
    let file = ok(deck().add("/slide[1]", chart)).file;
    assert_eq!(prop(&file, path, "name").as_deref(), Some("Revenue"));
    let edited = ok(file.set(
        path,
        props! {Key::wire("name")=>"Totals", Key::wire("alt")=>"Quarterly totals"},
    ));
    let read = reopen(&edited, true);
    assert_eq!(prop(&read, path, "name").as_deref(), Some("Totals"));
    assert_eq!(
        prop(&read, path, "alt").as_deref(),
        Some("Quarterly totals")
    );
    assert_eq!(prop(&read, path, "chartFill").as_deref(), Some("#FFEEDD"));
}

#[test]
fn docx_charts_round_trip_through_every_path() {
    let file = document();
    let added = file
        .add(
            "/body/p[2]",
            column()
                .prop(litchi_ops::Key::wire("width"), "16cm")
                .prop(litchi_ops::Key::wire("height"), "9cm"),
        )
        .unwrap();
    assert_eq!(added.path.to_string(), "/body/p[2]/chart[1]");
    let file = added.file;
    let extended = file
        .add(
            "/body/p[2]",
            NewNode::wire("chart")
                .prop(litchi_ops::Key::wire("chartType"), "waterfall")
                .prop(litchi_ops::Key::wire("title"), "Cash")
                .prop(
                    litchi_ops::Key::wire("data"),
                    "Start:100,Q1:-30,Q2:50,End:120",
                )
                .prop(litchi_ops::Key::wire("increaseColor"), "00AA00")
                .prop(litchi_ops::Key::wire("decreaseColor"), "C00000")
                .prop(litchi_ops::Key::wire("totalColor"), "4472C4"),
        )
        .unwrap();
    assert_eq!(extended.path.to_string(), "/body/p[2]/chart[2]");
    let file = extended.file;
    for eager in [false, true] {
        let file = reopen(&file, eager);
        for path in ["/body/p[2]/chart[1]", "/chart[1]", "/body/chart[1]"] {
            assert_eq!(prop(&file, path, "chartType").as_deref(), Some("column"));
            assert_eq!(prop(&file, path, "title").as_deref(), Some("Sales"));
        }
        let chart = "/chart[1]";
        assert_eq!(
            prop(&file, chart, "categories").as_deref(),
            Some("Q1,Q2,Q3,Q4")
        );
        assert_eq!(prop(&file, chart, "seriesCount").as_deref(), Some("2"));
        assert_eq!(prop(&file, chart, "gapWidth").as_deref(), Some("80"));
        assert_eq!(prop(&file, chart, "catTitle").as_deref(), Some("Quarter"));
        assert_eq!(prop(&file, chart, "width").as_deref(), Some("16cm"));
        assert_eq!(prop(&file, chart, "name").as_deref(), Some("Sales"));
        let cash = "/chart[2]";
        assert_eq!(prop(&file, cash, "chartType").as_deref(), Some("waterfall"));
        assert_eq!(
            prop(&file, cash, "categories").as_deref(),
            Some("Start,Q1,Q2,End")
        );
        assert_eq!(
            prop(&file, cash, "increaseColor").as_deref(),
            Some("00AA00")
        );
        assert_eq!(file.query("chart").unwrap().count(), 2);
        assert!(file.get("/chart[3]").is_err());
    }

    // Set: titles, a new family, new data, the frame, a series color and a
    // formatting key; the embedded workbook follows.
    let edited = file
        .set(
            "/chart[1]",
            props! {
                litchi_ops::Key::wire("title") => "Revenue",
                litchi_ops::Key::wire("chartType") => "bar",
                litchi_ops::Key::wire("data") => "North:1,2,3,4",
                litchi_ops::Key::wire("width") => "10cm",
                litchi_ops::Key::wire("gapWidth") => "120",
                litchi_ops::Key::wire("series1.color") => "C00000",
            },
        )
        .unwrap();
    for eager in [false, true] {
        let file = reopen(&edited, eager);
        let chart = "/chart[1]";
        assert_eq!(prop(&file, chart, "chartType").as_deref(), Some("bar"));
        assert_eq!(prop(&file, chart, "title").as_deref(), Some("Revenue"));
        assert_eq!(prop(&file, chart, "seriesCount").as_deref(), Some("1"));
        assert_eq!(prop(&file, chart, "gapWidth").as_deref(), Some("120"));
        assert_eq!(prop(&file, chart, "colors").as_deref(), Some("C00000"));
        assert_eq!(prop(&file, chart, "width").as_deref(), Some("10cm"));
        assert_eq!(
            prop(&file, chart, "categories").as_deref(),
            Some("Q1,Q2,Q3,Q4")
        );
    }
    // The extended chart is rebuilt on every set; families do not cross.
    let retitled = edited
        .set(
            "/chart[2]",
            props! { litchi_ops::Key::wire("title") => "Cash flow", litchi_ops::Key::wire("chartType") => "funnel" },
        )
        .unwrap();
    let file = reopen(&retitled, true);
    assert_eq!(
        prop(&file, "/chart[2]", "chartType").as_deref(),
        Some("funnel")
    );
    assert_eq!(
        prop(&file, "/chart[2]", "title").as_deref(),
        Some("Cash flow")
    );
    let before = retitled.to_bytes().unwrap();
    let error = retitled
        .set(
            "/chart[2]",
            props! { litchi_ops::Key::wire("chartType") => "column" },
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedCapability);
    assert_eq!(retitled.to_bytes().unwrap(), before);
    // An exact no-op keeps every byte.
    let same = retitled
        .set(
            "/chart[1]",
            props! { litchi_ops::Key::wire("title") => "Revenue" },
        )
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), before);

    // Remove drops the drawing; the paragraph keeps its text.
    let removed = retitled.remove("/chart[1]").unwrap();
    let file = reopen(&removed, true);
    assert_eq!(file.query("chart").unwrap().count(), 1);
    assert_eq!(
        prop(&file, "/chart[1]", "chartType").as_deref(),
        Some("funnel")
    );
}

#[test]
fn docx_chart_adds_are_deterministic_and_refusals_change_nothing() {
    let file = document();
    let once = file.add("/body/p[1]", column()).unwrap().file;
    let twice = file.add("/body/p[1]", column()).unwrap().file;
    assert_eq!(once.to_bytes().unwrap(), twice.to_bytes().unwrap());
    let before = file.to_bytes().unwrap();
    for (node, code) in [
        (
            NewNode::wire("chart").prop(litchi_ops::Key::wire("title"), "x"),
            Code::MissingProperty,
        ),
        (
            NewNode::wire("chart")
                .prop(litchi_ops::Key::wire("data"), "A:1")
                .prop(litchi_ops::Key::wire("width"), "0cm"),
            Code::InvalidValue,
        ),
        (
            NewNode::wire("chart")
                .prop(litchi_ops::Key::wire("data"), "A:1")
                .prop(litchi_ops::Key::wire("chartType"), "nope"),
            Code::InvalidValue,
        ),
    ] {
        assert_eq!(file.add("/body/p[1]", node).unwrap_err().code(), code);
    }
    assert!(file.add("/body", column()).is_err());
    assert_eq!(file.to_bytes().unwrap(), before);
}

const EXTENDED: [&str; 7] = [
    "waterfall",
    "funnel",
    "treemap",
    "sunburst",
    "histogram",
    "pareto",
    "boxWhisker",
];

fn extended_chart(kind: &'static str) -> NewNode<'static> {
    let node = NewNode::wire("chart")
        .prop(litchi_ops::Key::wire("chartType"), kind)
        .prop(litchi_ops::Key::wire("title"), kind)
        .prop(litchi_ops::Key::wire("categories"), "A,B,C,D,E");
    match kind {
        "histogram" | "boxWhisker" => node
            .prop(
                litchi_ops::Key::wire("data"),
                "First:1,2,2,3,9;Second:4,5,5,6,1",
            )
            .prop(litchi_ops::Key::wire("legend"), "bottom"),
        _ => node.prop(litchi_ops::Key::wire("data"), "Values:50,-20,30,15,75"),
    }
}

#[test]
fn extended_chart_types_round_trip_on_every_host() {
    for kind in EXTENDED {
        for (file, parent, path) in [
            (deck(), "/slide[1]", "/slide[1]/chart[1]"),
            (workbook(), "/Sheet1", "/Sheet1/chart[1]"),
            (document(), "/body/p[2]", "/body/p[2]/chart[1]"),
        ] {
            let added = file.add(parent, extended_chart(kind)).unwrap();
            assert!(added.path.to_string().ends_with("/chart[1]"), "{kind}");
            for eager in [false, true] {
                let file = reopen(&added.file, eager);
                assert_eq!(prop(&file, path, "chartType").as_deref(), Some(kind));
                assert_eq!(prop(&file, path, "title").as_deref(), Some(kind));
            }
            let edited = added
                .file
                .set(path, props! { litchi_ops::Key::wire("title") => "Renamed", litchi_ops::Key::wire("legend") => "top" })
                .unwrap();
            let file = reopen(&edited, true);
            assert_eq!(
                prop(&file, path, "title").as_deref(),
                Some("Renamed"),
                "{kind}"
            );
            assert_eq!(
                prop(&file, path, "legend").as_deref(),
                Some("top"),
                "{kind}"
            );
        }
    }
}

#[test]
fn histogram_and_box_keys_read_back() {
    let file = workbook()
        .add(
            "/Sheet1",
            NewNode::wire("chart")
                .prop(litchi_ops::Key::wire("chartType"), "histogram")
                .prop(litchi_ops::Key::wire("data"), "Scores:1,2,2,3,9,12")
                .prop(litchi_ops::Key::wire("binCount"), "4")
                .prop(litchi_ops::Key::wire("intervalClosed"), "l")
                .prop(litchi_ops::Key::wire("overflowBin"), "10"),
        )
        .unwrap()
        .file
        .add(
            "/Sheet1",
            NewNode::wire("chart")
                .prop(litchi_ops::Key::wire("chartType"), "boxWhisker")
                .prop(litchi_ops::Key::wire("data"), "A:1,2,3;B:4,5,6")
                .prop(litchi_ops::Key::wire("quartileMethod"), "inclusive"),
        )
        .unwrap()
        .file
        .add(
            "/Sheet1",
            NewNode::wire("chart")
                .prop(litchi_ops::Key::wire("chartType"), "treemap")
                .prop(litchi_ops::Key::wire("categories"), "A,B,C")
                .prop(litchi_ops::Key::wire("data"), "Size:3,2,1")
                .prop(litchi_ops::Key::wire("parentLabelLayout"), "banner"),
        )
        .unwrap()
        .file;
    let file = reopen(&file, true);
    assert_eq!(
        prop(&file, "/Sheet1/chart[1]", "binCount").as_deref(),
        Some("4")
    );
    assert_eq!(
        prop(&file, "/Sheet1/chart[1]", "intervalClosed").as_deref(),
        Some("l")
    );
    assert_eq!(
        prop(&file, "/Sheet1/chart[2]", "quartileMethod").as_deref(),
        Some("inclusive")
    );
    assert_eq!(
        prop(&file, "/Sheet1/chart[3]", "parentLabelLayout").as_deref(),
        Some("banner")
    );
    let edited = file
        .set(
            "/Sheet1/chart[1]",
            props! { litchi_ops::Key::wire("binSize") => "2.5" },
        )
        .unwrap();
    assert_eq!(
        prop(&reopen(&edited, true), "/Sheet1/chart[1]", "binSize").as_deref(),
        Some("2.5")
    );
}

#[test]
fn chart_sets_cover_type_data_geometry_axes_and_colors() {
    for (file, parent, path, x) in [
        (deck(), "/slide[1]", "/slide[1]/chart[1]", "2in"),
        (workbook(), "/Sheet1", "/Sheet1/chart[1]", "3"),
    ] {
        let file = file.add(parent, column()).unwrap().file;
        let edited = ok(file.set(
            path,
            props! {
                litchi_ops::Key::wire("chartType") => "line",
                litchi_ops::Key::wire("data") => "North:5,6,7,8;South:1,2,3,4",
                litchi_ops::Key::wire("x") => x,
                litchi_ops::Key::wire("axisMax") => "50",
            },
        ));
        let edited = ok(edited.set(
            &format!("{path}/axis[@role=value]"),
            props! { litchi_ops::Key::wire("min") => "-5" },
        ));
        let edited = ok(edited.set(
            &format!("{path}/series[2]"),
            props! { litchi_ops::Key::wire("color") => "70AD47" },
        ));
        let edited = ok(edited.set(
            path,
            props! { litchi_ops::Key::wire("axisTitle") => "Count" },
        ));
        for eager in [false, true] {
            let file = reopen(&edited, eager);
            assert_eq!(prop(&file, path, "chartType").as_deref(), Some("line"));
            assert_eq!(
                prop(&file, &format!("{path}/series[1]"), "name").as_deref(),
                Some("North")
            );
            assert_eq!(
                prop(&file, &format!("{path}/series[2]"), "color").as_deref(),
                Some("70AD47")
            );
            let axis = format!("{path}/axis[@role=value]");
            assert_eq!(prop(&file, &axis, "max").as_deref(), Some("50"));
            assert_eq!(prop(&file, &axis, "min").as_deref(), Some("-5"));
            assert_eq!(prop(&file, &axis, "title").as_deref(), Some("Count"));
            assert_eq!(prop(&file, path, "axisMin").as_deref(), Some("-5"));
            assert_eq!(
                prop(&file, path, "gapWidth").as_deref(),
                None,
                "a line chart has no gap"
            );
            let expected_x = if path.starts_with("/slide") {
                "5.08cm"
            } else {
                "3"
            };
            assert_eq!(prop(&file, path, "x").as_deref(), Some(expected_x));
        }
    }
}

#[test]
fn shared_chart_axes_round_trip() {
    use litchi_ops::Key;
    for (source, parent) in [
        (document(), "/body/p[2]"),
        (deck(), "/slide[1]"),
        (workbook(), "/Sheet1"),
    ] {
        let added = ok(source.add(
            parent,
            column()
                .prop(Key::wire("axisfont"), "11:114477:Calibri")
                .prop(Key::wire("labelrotation"), "-30")
                .prop(Key::wire("axisline"), "123456:1.5:dash")
                .prop(Key::wire("ticklabelskip"), 2)
                .prop(Key::wire("labeloffset"), 125)
                .prop(Key::wire("axisorientation"), "maxMin")
                .prop(Key::wire("axisnumfmt"), "#,##0.00")
                .prop(Key::wire("majorTickMark"), "outside")
                .prop(Key::wire("minorTickMark"), "inside")
                .prop(Key::wire("tickLabelPos"), "low")
                .prop(Key::wire("crossBetween"), "midCat")
                .prop(Key::wire("crosses"), "min")
                .prop(Key::wire("majorunit"), 20)
                .prop(Key::wire("minorunit"), 5)
                .prop(Key::wire("dispunits"), "thousands")
                .prop(Key::wire("catAxisVisible"), false),
        ));
        let chart = added.path.to_string();
        let cat = format!("{chart}/axis[@role=category]");
        let val = format!("{chart}/axis[@role=value]");
        let f = reopen(&added.file, false);
        for (k, v) in [
            ("minorTickMark", "in"),
            ("majorTickMark", "out"),
            ("tickLabelPos", "low"),
            ("crossBetween", "midCat"),
            ("crosses", "min"),
            ("catAxisVisible", "false"),
        ] {
            assert_eq!(prop(&f, &chart, k).as_deref(), Some(v), "{chart} {k}");
        }
        for (k, v) in [
            ("axisOrientation", "maxMin"),
            ("axisTitle", "Units"),
            ("axisNumFmt", "#,##0.00"),
            ("majorUnit", "20"),
            ("minorUnit", "5"),
            ("dispUnits", "thousands"),
        ] {
            assert_eq!(prop(&f, &val, k).as_deref(), Some(v), "{val} {k}");
        }
        for (k, v) in [
            ("axisFont", "Calibri"),
            ("labelRotation", "-30"),
            ("labelOffset", "125"),
            ("tickLabelSkip", "2"),
            ("visible", "false"),
        ] {
            assert_eq!(prop(&f, &cat, k).as_deref(), Some(v), "{cat} {k}");
        }
        let f = ok(f.set(
            &chart,
            props! {
                Key::wire("crossesAt") => 10,
                Key::wire("valAxisVisible") => true,
                Key::wire("axisMin") => 1,
                Key::wire("axisMax") => 1000,
                Key::wire("catAxisLine") => "112233:1",
                Key::wire("valAxisLine") => "none",
            },
        ));
        let f = ok(f.set(
            &val,
            props! {
                Key::wire("format") => "0.0",
                Key::wire("majorGridlines") => false,
                Key::wire("minorGridlines") => true,
                Key::wire("labelRotation") => 45,
                Key::wire("logBase") => 10,
            },
        ));
        let f = reopen(&f, true);
        assert_eq!(prop(&f, &chart, "crosses"), None);
        assert_eq!(prop(&f, &chart, "crossesAt").as_deref(), Some("10"));
        for (k, v) in [
            ("axisMin", "1"),
            ("axisMax", "1000"),
            ("logBase", "10"),
            ("majorGridlines", "false"),
            ("minorGridlines", "true"),
            ("labelRotation", "45"),
            ("format", "0.0"),
        ] {
            assert_eq!(prop(&f, &val, k).as_deref(), Some(v), "{val} {k}");
        }
        assert!(f.set(&cat, props! {Key::wire("logBase")=>10}).is_err());
        assert!(
            f.set(&val, props! {Key::wire("labelRotation")=>91})
                .is_err()
        );
        assert!(
            f.set(&chart, props! {Key::wire("labelOffset")=>1001})
                .is_err()
        );
    }
}

#[cfg(feature = "xlsb")]
#[test]
fn binary_chart_batches_axis_fill_and_series_changes() {
    use litchi_ops::{BatchItem, BatchMode, Key, Props};
    let bytes =
        include_bytes!("../../../test-data/microsoft-office/excel/excel-chart-families.xlsb");
    let book = ok(litchi_ops::open_bytes(bytes.to_vec()));
    let chart = "/Line_013/chart[1]";
    let axis = "/Line_013/chart[1]/axis[@role=value]";
    let series = "/Line_013/chart[1]/series[1]";
    let mut mixed = BatchItem::new("set");
    mixed.path = Some(chart.into());
    mixed.props = Some(
        Props::new()
            .with(Key::wire("axisMin"), 1)
            .with(Key::wire("axisFont"), "11:447711:Calibri")
            .with(Key::wire("chartFill"), "FFEEDD")
            .with(Key::wire("droplines"), "true")
            .with(Key::wire("markerColor"), "114477"),
    );
    let mut label = BatchItem::new("set");
    label.path = Some(chart.into());
    label.props = Some(Props::new().with(Key::wire("labelFont.name"), "Arial"));
    let commit = ok(book.batch([mixed, label], BatchMode::Atomic));
    let read = reopen(commit.file(), true);
    for (path, key, expected) in [
        (axis, "min", "1"),
        (axis, "axisFont", "Calibri"),
        (chart, "chartFill", "#FFEEDD"),
        (chart, "labelFont.name", "Arial"),
        (chart, "droplines", "true"),
        (series, "markerColor", "#114477"),
    ] {
        assert_eq!(prop(&read, path, key).as_deref(), Some(expected), "{key}");
    }
    let original = ok(commit.patch().inverse().apply(commit.file()));
    assert_eq!(original.to_bytes().unwrap(), book.to_bytes().unwrap());
}

#[cfg(feature = "xlsb")]
#[test]
fn binary_chart_uses_drawingml_axis_properties() {
    use litchi_ops::Key;
    let bytes =
        include_bytes!("../../../test-data/microsoft-office/excel/excel-chart-families.xlsb");
    let book = ok(litchi_ops::open_bytes(bytes.to_vec()));
    let chart = "/Line_013/chart[1]";
    let axis = "/Line_013/chart[1]/axis[@role=value]";
    // XLSB already supports category bounds on an existing axis.
    let bounded = ok(book.set(
        "/Line_013/chart[1]/axis[@role=category]",
        props! {Key::wire("min") => 1, Key::wire("max") => 9},
    ));
    let pkg = litchi_opc::OpcPackage::from_bytes(&bounded.to_bytes().unwrap(), Default::default())
        .unwrap();
    let xml = pkg
        .get_part(&litchi_opc::PackURI::new("/xl/charts/chart1.xml").unwrap())
        .unwrap()
        .blob();
    let part =
        litchi_drawingml::chart::reader::read(xml, &litchi_drawingml::chart::Limits::DEFAULT)
            .unwrap();
    let litchi_drawingml::chart::Axis::Category(category) = &part.plot_area.axes[0] else {
        panic!("expected the horizontal category axis")
    };
    assert_eq!((category.min, category.max), (Some(1.0), Some(9.0)));
    let f = ok(book.set(
        chart,
        props! {
            Key::wire("axisorientation") => "maxMin",
            Key::wire("valaxisvisible") => true,
            Key::wire("majorunit") => 20,
            Key::wire("minorunit") => 5,
        },
    ));
    let f = ok(f.set(
        axis,
        props! {
            Key::wire("dispUnits") => "thousands",
            Key::wire("labelRotation") => -45,
        },
    ));
    let read = reopen(&f, true);
    for (key, expected) in [
        ("majorUnit", "20"),
        ("minorUnit", "5"),
        ("axisOrientation", "maxMin"),
        ("dispUnits", "thousands"),
        ("labelRotation", "-45"),
    ] {
        assert_eq!(prop(&read, axis, key).as_deref(), Some(expected), "{key}");
    }
    assert!(
        book.set("/Pie_013/chart[1]", props! {Key::wire("axisVisible")=>true})
            .is_err()
    );
}

#[test]
fn logarithmic_axes_require_a_valid_base_and_positive_minimum() {
    use litchi_ops::Key;
    let chart = "/Sheet1/chart[1]";
    let axis = "/Sheet1/chart[1]/axis[@role=value]";
    let source = workbook();
    let error = source
        .add(
            "/Sheet1",
            column()
                .prop(Key::wire("axisMin"), 0)
                .prop(Key::wire("logBase"), 10),
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::InvalidValue);
    let f = ok(source.add("/Sheet1", column())).file;
    for path in [chart, axis] {
        for base in ["0", "1", "1.99", "1001"] {
            assert_eq!(
                f.set(path, props! {Key::wire("logBase")=>base})
                    .unwrap_err()
                    .code(),
                Code::InvalidValue
            );
        }
    }
    let err = f
        .set(
            chart,
            props! {Key::wire("axisMin")=>0,Key::wire("logBase")=>10},
        )
        .unwrap_err();
    assert_eq!(err.code(), Code::InvalidValue);
    assert!(
        err.to_string()
            .contains("logarithmic axis minimum must be greater than 0")
    );
    let linear = ok(f.set(chart, props! {Key::wire("axisMin")=>-1}));
    assert_eq!(
        linear
            .set(chart, props! {Key::wire("logBase")=>2})
            .unwrap_err()
            .code(),
        Code::InvalidValue
    );
    let log = ok(linear.set(
        chart,
        props! {Key::wire("logBase")=>1000,Key::wire("axisMin")=>1},
    ));
    assert_eq!(prop(&log, axis, "logBase").as_deref(), Some("1000"));
    assert_eq!(
        log.set(axis, props! {Key::wire("min")=>0})
            .unwrap_err()
            .code(),
        Code::InvalidValue
    );
    for off in ["false", "none", "linear", "no"] {
        let cleared = ok(log.set(
            chart,
            props! {Key::wire("axisMin")=>0,Key::wire("logBase")=>off},
        ));
        assert_eq!(prop(&cleared, axis, "logBase"), None);
    }
}

#[test]
fn changing_chart_family_never_replays_old_axis_ids() {
    use litchi_ops::Key;
    let chart = "/Sheet1/chart[1]";
    for (from, to) in [
        ("column", "pie"),
        ("column", "doughnut"),
        ("column", "scatter"),
        ("line", "bar"),
    ] {
        let f = ok(workbook().add(
            "/Sheet1",
            NewNode::wire("chart")
                .prop(Key::wire("chartType"), from)
                .prop(Key::wire("categories"), "1,2,3")
                .prop(Key::wire("data"), "A:1,2,3"),
        ))
        .file;
        let edit = ok(f.set(
            chart,
            props! {Key::wire("tickLabelSkip")=>2,Key::wire("logBase")=>10},
        ));
        // Like any source with formatting outside the authoring spec, a rebuild
        // must refuse to lose that formatting.
        let error = edit
            .set(chart, props! {Key::wire("chartType")=>to})
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedCapability);
        assert!(!error.to_string().contains("50000000"));

        let ranged = ok(f.set(chart, props! {Key::wire("axisMin")=>1}));
        let rebuilt = ok(ranged.set(chart, props! {Key::wire("chartType")=>to}));
        assert_eq!(prop(&rebuilt, chart, "chartType").as_deref(), Some(to));
    }
    let f = ok(workbook().add("/Sheet1", column())).file;
    let bar = ok(f.set(
        chart,
        props! {Key::wire("chartType")=>"bar",Key::wire("tickLabelSkip")=>2},
    ));
    assert_eq!(prop(&bar, chart, "tickLabelSkip").as_deref(), Some("2"));
    assert_eq!(
        f.set(
            chart,
            props! {Key::wire("chartType")=>"pie",Key::wire("minorUnit")=>5}
        )
        .unwrap_err()
        .code(),
        Code::UnsupportedCapability
    );
}

#[test]
fn chart_axis_tokens_and_limits_are_property_specific() {
    use litchi_ops::Key;
    let chart = "/Sheet1/chart[1]";
    let f = ok(workbook().add("/Sheet1", column())).file;
    for value in ["nextTo", "high", "low", "none"] {
        assert_eq!(
            f.set(chart, props! {Key::wire("axisPosition")=>value})
                .unwrap_err()
                .code(),
            Code::InvalidValue
        );
        let edited = ok(f.set(chart, props! {Key::wire("tickLabelPos")=>value}));
        assert_eq!(prop(&edited, chart, "tickLabelPos").as_deref(), Some(value));
    }
    for n in [0, 65536, 4294967295_i64] {
        assert_eq!(
            f.set(chart, props! {Key::wire("tickLabelSkip")=>n})
                .unwrap_err()
                .code(),
            Code::InvalidValue
        );
    }
    let edited = ok(f.set(
        chart,
        props! {
            Key::wire("axisPosition")=>"top",
            Key::wire("dispUnits")=>"100000",
            Key::wire("tickLabelSkip")=>65535,
            Key::wire("axisNumFmt")=>"0".repeat(255)
        },
    ));
    assert_eq!(
        prop(&edited, chart, "tickLabelSkip").as_deref(),
        Some("65535")
    );
    assert_eq!(
        prop(&edited, chart, "dispUnits").as_deref(),
        Some("hundredThousands")
    );
    let err = f
        .set(chart, props! {Key::wire("axisNumFmt")=>"0".repeat(256)})
        .unwrap_err();
    assert_eq!(err.code(), Code::InvalidValue);
    assert!(err.to_string().contains("255"));
}

#[test]
fn tick_shortcuts_include_secondary_axes_and_skip_deleted_axes() {
    use litchi_ops::Key;
    let bytes =
        include_bytes!("../../../test-data/microsoft-office/excel/excel-chart-families.xlsx");
    let f = ok(litchi_ops::open_bytes(bytes.to_vec()));
    let chart = "/sheet[18]/chart[1]";
    assert_eq!(prop(&f, chart, "majorTickMark"), None);
    let edited = ok(f.set(
        chart,
        props! {
            Key::wire("majorTickMark")=>"cross",
            Key::wire("minorTickMark")=>"in",
            Key::wire("tickLabelPos")=>"high"
        },
    ));
    assert_eq!(
        prop(&edited, chart, "majorTickMark").as_deref(),
        Some("cross")
    );
    assert_eq!(
        prop(&edited, "/sheet[18]/chart[1]/axis[@role=value2]", "role").as_deref(),
        Some("value2")
    );
    let pkg = litchi_opc::OpcPackage::from_bytes(&edited.to_bytes().unwrap(), Default::default())
        .unwrap();
    let part = pkg
        .get_part(&litchi_opc::PackURI::new("/xl/charts/chart17.xml").unwrap())
        .unwrap();
    let xml = std::str::from_utf8(part.blob()).unwrap();
    for wire in [
        r#"majorTickMark val="cross""#,
        r#"minorTickMark val="in""#,
        r#"tickLblPos val="high""#,
    ] {
        assert_eq!(xml.matches(wire).count(), 3, "{wire}");
    }
    assert_eq!(xml.matches(r#"majorTickMark val="out""#).count(), 1);
}

#[test]
fn axis_title_removal_and_mixed_rotation_readback() {
    use litchi_ops::Key;
    let f = ok(workbook().add("/Sheet1", column().prop(Key::wire("labelRotation"), 15))).file;
    let chart = "/Sheet1/chart[1]";
    let axis = "/Sheet1/chart[1]/axis[@role=value]";
    assert_eq!(prop(&f, chart, "labelRotation").as_deref(), Some("15"));
    let f = ok(f.set(
        axis,
        props! { Key::wire("labelRotation")=>30, Key::wire("title")=>"None" },
    ));
    assert_eq!(prop(&f, axis, "title"), None);
    assert_eq!(prop(&f, chart, "labelRotation"), None);
    assert_eq!(prop(&f, axis, "labelRotation").as_deref(), Some("30"));
    let e = f
        .set(
            "/Sheet1/chart[1]/axis[@role=category]",
            props! {Key::wire("dispUnits")=>"millions"},
        )
        .unwrap_err();
    assert_eq!(e.code(), Code::UnsupportedCapability);
    assert!(e.to_string().contains("category axis"));
}

#[test]
fn chart_text_and_fills_round_trip_on_each_host() {
    use litchi_ops::Key;
    for (file, parent, path) in [
        (deck(), "/slide[1]", "/slide[1]/chart[1]"),
        (workbook(), "/Sheet1", "/Sheet1/chart[1]"),
        (document(), "/body/p[2]", "/chart[1]"),
    ] {
        let node = column()
            .prop(Key::wire("title.bold"), true)
            .prop(Key::wire("title.size"), "16pt")
            .prop(Key::wire("title.font"), "A & B")
            .prop(Key::wire("title.color"), "red")
            .prop(Key::wire("titleoverlay"), true)
            .prop(Key::wire("legend.font"), "12:333333:Arial")
            .prop(Key::wire("dataLabels"), "value")
            .prop(Key::wire("labelfont"), "9:112233:true:Calibri")
            .prop(Key::wire("chartareafill"), "EEEEFF")
            .prop(Key::wire("plotareafill"), "none")
            .prop(Key::wire("roundedCorners"), true)
            .prop(Key::wire("styleid"), "2")
            .prop(Key::wire("gradientfill"), "112233-ABCDEF:90");
        let added = ok(file.add(parent, node)).file;
        let added = reopen(&added, false);
        for (key, value) in [
            ("title.bold", "true"),
            ("title.size", "16pt"),
            ("title.color", "#FF0000"),
            ("title.font", "A & B"),
            ("title.overlay", "true"),
            ("legendFont", "12:333333:Arial"),
            ("labelFont.size", "9pt"),
            ("labelFont.color", "#112233"),
            ("labelFont.bold", "true"),
            ("labelFont.name", "Calibri"),
            ("chartFill", "#EEEEFF"),
            ("plotFill", "none"),
            ("roundedCorners", "true"),
            ("style", "2"),
            ("gradient", "112233-ABCDEF:90"),
        ] {
            assert_eq!(
                prop(&added, path, key).as_deref(),
                Some(value),
                "{path} {key}"
            );
        }
        let edited=ok(added.set(path,props!{
            Key::wire("title.bold")=>false, Key::wire("title.color")=>"accent2", Key::wire("labelFont.bold")=>false, Key::wire("labelFont.size")=>10.5,
            Key::wire("chartFill")=>"FAFAFA", Key::wire("plotFill")=>"FF0000-00FF00:45",
            Key::wire("plotarea.border")=>"000000:0.5:dash", Key::wire("chartarea.border")=>"none",
            Key::wire("gradients")=>"111111-222222:90;333333-444444:45",Key::wire("style")=>"none"
        }));
        let file = reopen(&edited, true);
        for (key, value) in [
            ("title.color", "accent2"),
            ("title.font", "A & B"),
            ("labelFont.size", "10.5pt"),
            ("labelFont.name", "Calibri"),
            ("plotFill", "FF0000-00FF00:45"),
            ("gradient", "111111-222222:90"),
        ] {
            assert_eq!(
                prop(&file, path, key).as_deref(),
                Some(value),
                "{path} {key}"
            );
        }
        assert_eq!(prop(&file, path, "title.bold"), None);
        assert_eq!(prop(&file, path, "labelFont.bold"), None);
        assert_eq!(prop(&file, path, "style"), None);
        let solid = ok(file.set(path, props! {Key::wire("area.fill")=>"ABCDEF"}));
        assert_eq!(prop(&solid, path, "gradient"), None);
        for (key, value) in [
            ("view3d.rotateX", "10"),
            ("style", "49"),
            ("gradient", "red"),
            ("title.size", "0pt"),
        ] {
            assert!(
                file.set(path, props! {Key::wire(key)=>value}).is_err(),
                "{path} {key}"
            );
        }
    }
}

#[test]
fn partial_3d_edits_keep_the_other_angles() {
    use litchi_ops::Key;
    let path = "/Sheet1/chart[1]";
    let node = NewNode::wire("chart")
        .prop(Key::wire("chartType"), "column3d")
        .prop(Key::wire("data"), "Sales:1,2")
        .prop(Key::wire("view3d.rotateX"), -20)
        .prop(Key::wire("view3d.rotateY"), 350)
        .prop(Key::wire("view3d.perspective"), 40);
    let added = ok(workbook().add("/Sheet1", node)).file;
    let file = reopen(
        &ok(added.set(path, props! {Key::wire("view3d.rotateY")=>70})),
        false,
    );
    for (key, value) in [
        ("view3d.rotateX", "-20"),
        ("view3d.rotateY", "70"),
        ("view3d.perspective", "40"),
    ] {
        assert_eq!(prop(&file, path, key).as_deref(), Some(value));
    }
    assert!(
        file.set(path, props! {Key::wire("view3d.rotateX")=>91})
            .is_err()
    );
}

#[test]
fn setting_a_font_does_not_enable_missing_labels() {
    use std::io::{Cursor, Read};
    let file = litchi_ops::open(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/ooxml/defined-names/chart-usershape.xlsx"
    ))
    .unwrap();
    let path = "/sheet[1]/chart[1]";
    assert_eq!(prop(&file, path, "roundedCorners"), None);
    let square = ok(file.set(
        path,
        props! {litchi_ops::Key::wire("roundedCorners")=>false},
    ));
    assert_eq!(
        prop(&square, path, "roundedCorners").as_deref(),
        Some("false")
    );
    for (key, value) in [("labelFont.size", "10"), ("labelfont", "10:333333:Arial")] {
        let changed = ok(file.set(path, props! { litchi_ops::Key::wire(key) => value }));
        let mut package = zip::ZipArchive::new(Cursor::new(changed.to_bytes().unwrap())).unwrap();
        let mut xml = String::new();
        package
            .by_name("xl/charts/chart1.xml")
            .unwrap()
            .read_to_string(&mut xml)
            .unwrap();
        assert!(xml.contains(concat!(
            r#"</c:txPr><c:showLegendKey val="0"/><c:showVal val="0"/>"#,
            r#"<c:showCatName val="0"/><c:showSerName val="0"/>"#,
            r#"<c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>"#
        )));
        assert_eq!(
            prop(&reopen(&changed, false), path, "dataLabels"),
            prop(&file, path, "dataLabels")
        );
    }
}

#[test]
fn chart_formatting_is_independent_of_the_authoring_family() {
    let file = litchi_ops::open(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/microsoft-office/excel/excel-chart-families.xlsx"
    ))
    .unwrap();
    for sheet in [5, 13, 15] {
        let path = format!("/sheet[{sheet}]/chart[1]");
        assert_eq!(prop(&file, &path, "chartFill").as_deref(), Some("bg1"));
        assert!(prop(&file, &path, "legendFont").is_some());
        let changed = ok(file.set(
            path.as_str(),
            props! {
                litchi_ops::Key::wire("chartFill")=>"FF0000",
                litchi_ops::Key::wire("plotFill")=>"00EEFF",
                litchi_ops::Key::wire("legendFont")=>"11:00FF00:Arial",
                litchi_ops::Key::wire("gradient")=>"ABCDEF-FF00AA:45",
            },
        ));
        let after = reopen(&changed, false);
        for (key, expected) in [
            ("chartFill", "#FF0000"),
            ("plotFill", "#00EEFF"),
            ("legendFont", "11:00FF00:Arial"),
            ("gradient", "ABCDEF-FF00AA:45"),
        ] {
            assert_eq!(
                prop(&after, &path, key).as_deref(),
                Some(expected),
                "{path} {key}"
            );
        }
    }
}

#[test]
fn chart_format_errors_name_the_requested_field() {
    use litchi_ops::Key;
    for (file, parent) in [
        (deck(), "/slide[1]"),
        (workbook(), "/Sheet1"),
        (document(), "/body/p[2]"),
    ] {
        for (key, value) in [
            ("title.bold", "true"),
            ("legendFont", "12:333333"),
            ("view3d.rotateX", "30"),
        ] {
            let node = NewNode::wire("chart")
                .prop(Key::wire("data"), "A:1,2")
                .prop(Key::wire("legend"), "none")
                .prop(Key::wire(key), value);
            let error = file.add(parent, node).unwrap_err();
            assert_eq!(error.property_wire(), Some(key), "{error}");
        }
    }
    for ext in ["xlsx", "xlsb"] {
        let file = litchi_ops::open(format!(
            "{}/../../test-data/microsoft-office/excel/excel-chart-families.{ext}",
            env!("CARGO_MANIFEST_DIR")
        ))
        .unwrap();
        let error = file
            .set(
                "/sheet[5]/chart[1]",
                props! {Key::wire("chartFill")=>"778899", Key::wire("labelfont")=>"10:222222"},
            )
            .unwrap_err();
        assert_eq!(error.property_wire(), Some("labelfont"), "{error}");
    }
}

#[test]
fn chart_queries_accept_direct_color_mappings_and_text_x_values() {
    for fixture in [
        "ooxml/xlsx/StructuredRefs-lots-with-lookups.xlsx",
        "poi/test-data/spreadsheet/StructuredRefs-lots-with-lookups.xlsx",
        "ooxml/pptx/scatter-chart.pptx",
    ] {
        let file = ok(litchi_ops::open(format!(
            "{}/../../test-data/{fixture}",
            env!("CARGO_MANIFEST_DIR")
        )));
        let chart = ok(ok(file.query("chart")).next().unwrap());
        let path = chart.positional_path().to_string();
        if fixture.ends_with(".pptx") {
            assert!(
                prop(&file, &path, "categories")
                    .unwrap()
                    .contains("1st Qtr")
            );
        } else {
            assert!(prop(&file, &path, "seriesCount").is_some(), "{fixture}");
        }
    }
}

#[test]
fn shared_plot_options_round_trip_on_compatible_groups() {
    use litchi_ops::Key;
    for (file, parent) in [
        (document(), "/body/p[2]"),
        (deck(), "/slide[1]"),
        (workbook(), "/Sheet1"),
    ] {
        let chart = NewNode::wire("chart")
            .prop(Key::wire("chartType"), "combo")
            .prop(Key::wire("data"), "A:1,2;B:3,4;C:5,6")
            .prop(Key::wire("comboTypes"), "column,line,area")
            .prop(Key::wire("dispBlanksAs"), "span")
            .prop(Key::wire("plotvisonly"), false)
            .prop(Key::wire("dataTable"), true)
            .prop(Key::wire("droplines"), "808080:0.5:dash")
            .prop(Key::wire("hilowlines"), "true")
            .prop(Key::wire("updownbars"), "150:00AA00:FF0000")
            .prop(Key::wire("serlines"), "true");
        let added = ok(file.add(parent, chart));
        let path = added.path.to_string();
        let read = reopen(&added.file, false);
        for (key, value) in [
            ("dispBlanksAs", "span"),
            ("plotvisonly", "false"),
            ("dataTable", "true"),
            ("droplines", "808080:0.5:dash"),
            ("hilowlines", "true"),
            ("updownbars", "150:00AA00:FF0000"),
            ("serlines", "true"),
        ] {
            assert_eq!(
                prop(&read, &path, key).as_deref(),
                Some(value),
                "{path} {key}"
            );
        }
        let changed = ok(read.set(&path,props!{Key::wire("droplines")=>"none",Key::wire("dataTable")=>false,Key::wire("updownbars")=>"false"}));
        let changed = reopen(&changed, true);
        for key in ["droplines", "dataTable", "updownbars"] {
            assert_eq!(prop(&changed, &path, key).as_deref(), Some("false"));
        }
        assert_eq!(prop(&changed, &path, "bubbleScale"), None);
        let err = changed
            .set(&path, props! {Key::wire("bubbleScale")=>40})
            .unwrap_err();
        assert_eq!(err.property_wire(), Some("bubbleScale"));
        assert!(err.to_string().contains("combo"), "{err}");
    }
}

#[test]
fn plot_options_are_family_specific() {
    use litchi_ops::Key;
    for (family, pairs) in [
        ("bar3d", &[("gapdepth", "500"), ("shape", "coneToMax")][..]),
        (
            "bubble",
            &[
                ("bubbleScale", "300"),
                ("shownegbubbles", "true"),
                ("sizerepresents", "width"),
            ],
        ),
        ("pie", &[("leaderlines", "true")]),
    ] {
        let mut chart = NewNode::wire("chart")
            .prop(Key::wire("chartType"), family)
            .prop(Key::wire("data"), "A:1,2");
        if family == "pie" {
            chart = chart.prop(Key::wire("dataLabels"), "percent");
        }
        for &(key, value) in pairs {
            chart = chart.prop(Key::wire(key), value);
        }
        let added = ok(workbook().add("/Sheet1", chart));
        let file = reopen(&added.file, true);
        let path = "/Sheet1/chart[1]";
        for &(key, value) in pairs {
            assert_eq!(
                prop(&file, path, key).as_deref(),
                Some(value),
                "{family} {key}"
            );
        }
        assert!(file.set(path, props! {Key::wire("gapdepth")=>501}).is_err());
        assert!(
            file.set(path, props! {Key::wire("bubbleScale")=>301})
                .is_err()
        );
    }
    let err = workbook()
        .add("/Sheet1", column().prop(Key::wire("shape"), "box"))
        .unwrap_err();
    assert!(err.to_string().contains("column"), "{err}");
}

#[test]
fn worksheet_chart_anchor_uses_two_cell_markers() {
    use litchi_ops::Key;
    let file = ok(workbook().add("/Sheet1", column().prop(Key::wire("anchor"), "D2:J18"))).file;
    let path = "/Sheet1/chart[1]";
    for (key, expected) in [("x", "3"), ("y", "1"), ("width", "7"), ("height", "17")] {
        assert_eq!(prop(&file, path, key).as_deref(), Some(expected));
    }
    let file = ok(file.set(
        path,
        props! {Key::wire("anchor")=>"B4:H11",Key::wire("x")=>10},
    ));
    assert_eq!(prop(&reopen(&file, true), path, "x").as_deref(), Some("1"));
    assert!(
        file.set(path, props! {Key::wire("anchor")=>"D2:B3"})
            .is_err()
    );
}

#[test]
fn visible_pie_labels_and_table_support_are_checked_before_editing() {
    use litchi_ops::Key;
    let file = litchi_ops::open(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/poi/test-data/spreadsheet/45540_classic_Header.xlsx"
    ))
    .unwrap();
    let path = "/sheet[3]/chart[1]";
    assert_eq!(prop(&file, path, "leaderlines").as_deref(), Some("true"));
    let changed = ok(file.set(path, props! {Key::wire("leaderlines")=>false}));
    assert_eq!(
        prop(&reopen(&changed, false), path, "leaderlines").as_deref(),
        Some("false")
    );
    let error = changed
        .set(path, props! {Key::wire("dataTable")=>true})
        .unwrap_err();
    assert_eq!(error.property_wire(), Some("dataTable"));
    for option in ["leaderlines", "dataTable"] {
        let chart = NewNode::wire("chart")
            .prop(Key::wire("chartType"), "pie")
            .prop(Key::wire("data"), "A:1,2")
            .prop(Key::wire(option), true);
        assert_eq!(
            workbook()
                .add("/Sheet1", chart)
                .unwrap_err()
                .property_wire(),
            Some(option)
        );
    }
}

#[test]
fn chart_anchor_reaches_the_last_row_and_column() {
    use litchi_ops::Key;
    let book = ok(workbook().add("/Sheet1", column().prop(Key::wire("anchor"), "XFD1048576"))).file;
    let path = "/Sheet1/chart[1]";
    for (key, value) in [
        ("x", "16383"),
        ("y", "1048575"),
        ("width", "1"),
        ("height", "1"),
    ] {
        assert_eq!(
            prop(&reopen(&book, false), path, key).as_deref(),
            Some(value)
        );
    }
    let moved = ok(book.set(path, props! {Key::wire("anchor")=>"A1:XFD1048576"}));
    assert_eq!(
        prop(&reopen(&moved, true), path, "width").as_deref(),
        Some("16384")
    );
    assert_eq!(prop(&moved, path, "height").as_deref(), Some("1048576"));
    for value in ["A1:XFE1", "A1:B1048577"] {
        let error = moved
            .set(path, props! {Key::wire("anchor")=>value})
            .unwrap_err();
        assert_eq!(error.property_wire(), Some("anchor"));
    }
}

#[test]
fn spreadsheet_dump_warns_once_per_sheet_with_charts() {
    let book = ok(workbook().add("/Sheet1", column())).file;
    let book = ok(book.add("/Sheet1", column())).file;
    let warnings = |book: &File| {
        book.dump()
            .unwrap()
            .warnings()
            .iter()
            .filter(|w| w.message().contains("skipped charts on /sheet["))
            .count()
    };
    assert_eq!(warnings(&book), 1);
    #[cfg(feature = "xlsb")]
    {
        let book = litchi_ops::open(concat!(
            env!("CARGO_MANIFEST_DIR"),
            "/../../test-data/microsoft-office/excel/excel-chart-families.xlsb"
        ))
        .unwrap();
        assert_eq!(warnings(&book), 17);
    }
}
