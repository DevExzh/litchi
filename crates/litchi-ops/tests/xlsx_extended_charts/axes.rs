//! Primary axes on authored charts and on an Excel chart with cached values.
use super::*;
use litchi_ops::batch::{Options, Unsupported};

fn axis(file: &File, path: &str, key: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .unwrap_or_else(|| panic!("{path} {key}"))
        .value()
        .to_string()
}

const INITIAL: [(&str, &str); 11] = [
    ("catTitle", "Month"),
    ("axisTitle", "Revenue"),
    ("axisFont", "11:112233:Arial"),
    ("axisMin", "-5"),
    ("axisMax", "30"),
    ("majorUnit", "10"),
    ("minorUnit", "2.5"),
    ("axisNumFmt", "0.00"),
    ("catAxisVisible", "false"),
    ("gridlines", "none"),
    ("minorGridlines", "888888:1:dash"),
];

#[test]
fn authored_axes_replay_and_keep_both_intervals() {
    for (format, parent) in [
        (FileFormat::Xlsx, "/Sheet1"),
        #[cfg(feature = "docx")]
        (FileFormat::Docx, "/body/p[1]"),
        #[cfg(feature = "pptx")]
        (FileFormat::Pptx, "/slide[1]"),
    ] {
        let blank = create(format).unwrap();
        let host = match format {
            FileFormat::Docx => {
                blank
                    .add(
                        "/body",
                        NewNode::wire("paragraph").prop(Key::wire("text"), "Income"),
                    )
                    .unwrap()
                    .file
            },
            FileFormat::Pptx => {
                blank
                    .add(
                        "/",
                        NewNode::wire("slide").prop(Key::wire("layout"), "Blank"),
                    )
                    .unwrap()
                    .file
            },
            _ => create(format).unwrap(),
        };
        for kind in ["waterfall", "histogram", "pareto", "boxWhisker"] {
            let node = NewNode::wire("chart")
                .prop(Key::wire("chartType"), kind)
                .prop(Key::wire("data"), "A:10,20,30")
                .with_props(Props::from_wire(INITIAL))
                .unwrap();
            let chart = host.add(parent, node).unwrap();
            let file = open_bytes(chart.file.to_bytes().unwrap()).unwrap();
            let path = format!("{parent}/chart[1]");
            if kind == "waterfall" {
                check_warnings(&file, &path);
            }
            let child = format!("{path}/axis[2]");
            let mut update = set(Props::from_wire([
                ("visible", "false"),
                ("majorUnit", "12"),
                ("minorUnit", "3"),
                ("format", "0%"),
                ("majorGridlines", "true"),
                ("minorGridlines", "false"),
            ]));
            update.path = Some(child.clone().into());
            let changed = file.apply(&update).unwrap();
            assert_eq!(axis(changed.file(), &child, "visible"), "false");
            assert_eq!(axis(changed.file(), &path, "minorUnit"), "3");
            assert!(!changed.file().apply(&update).unwrap().value().changed);
            let dump = file.dump().unwrap();
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let replay = blank.batch(dump.items(), mode).unwrap();
                for (k, v) in INITIAL {
                    let (address, name) = if k == "axisTitle" {
                        (&child, "title")
                    } else {
                        (&path, k)
                    };
                    assert_eq!(
                        axis(replay.file(), address, name),
                        v,
                        "{kind} {format:?} {name}"
                    );
                }
            }
        }
    }
}

fn excel() -> File {
    open_bytes(
        include_bytes!(
            "../../../../test-data/libreoffice-core/chart2/qa/extras/data/xlsx/boxWhisker.xlsx"
        )
        .to_vec(),
    )
    .unwrap()
}

#[test]
fn edits_keep_excel_data_and_unrelated_markup() {
    let source = excel();
    let original = source.to_bytes().unwrap();
    let xml = source::xml(&source);
    let initial = set(Props::from_wire(INITIAL));
    let styled = source.apply(&initial).unwrap();
    let edited = source::xml(styled.file());
    assert_eq!(
        xml.split("<cx:axis ").next(),
        edited.split("<cx:axis ").next()
    );
    assert!(edited.contains("minorUnit=\"2.5\""));
    for part in edited.split("<cx:axis ").skip(1) {
        let (title, labels) = part.split_once("</cx:title>").unwrap();
        assert!(title.contains("typeface=\"Arial\""));
        assert!(labels.contains("typeface=\"Arial\""));
    }
    assert_eq!(
        styled
            .patch()
            .inverse()
            .apply(styled.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        original
    );
    let before = styled.file().to_bytes().unwrap();
    let file = open_bytes(before.clone()).unwrap();
    assert_eq!(
        file.apply(&initial).unwrap().file().to_bytes().unwrap(),
        before
    );
    let other = set(Props::from_wire([
        ("axisVisible", "true"),
        ("axisNumFmt", "0%"),
        ("minorUnit", "1"),
        ("majorUnit", "5"),
        ("axisMax", "40"),
        ("axisMin", "0"),
        ("axisFont", "9:334455:Georgia"),
        ("axisTitle", "A & B"),
        ("catTitle", "Quarter"),
        ("gridlines", "true"),
        ("minorGridlines", "none"),
    ]));
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = file.batch([&other, &initial], mode).unwrap();
        assert!(!result.file().apply(&initial).unwrap().value().changed);
        assert_eq!(read(result.file(), "axisNumFmt"), "0.00");
        assert_eq!(read(result.file(), "catAxisVisible"), "false");
    }
}

#[test]
fn unsupported_axes_name_the_original_key_and_invalid_intervals_fail() {
    let file = create(FileFormat::Xlsx)
        .unwrap()
        .add(
            "/Sheet1",
            NewNode::wire("chart")
                .prop(Key::wire("chartType"), "funnel")
                .prop(Key::wire("data"), "A:3,2,1"),
        )
        .unwrap()
        .file;
    let options = Options::new().unsupported(Unsupported::Warn);
    for (key, v) in [("MiNoRUnit", "2"), ("ValAxisVisible", "false")] {
        for props in [
            [(key, v), ("catAxisVisible", "false")],
            [("catAxisVisible", "false"), (key, v)],
        ] {
            let item = set(Props::from_wire(props));
            let kept = file.apply_with(&item, &options).unwrap();
            assert_eq!(kept.value().warnings[0].property_wire(), Some(key));
            assert_eq!(read(kept.file(), "catAxisVisible"), "false");
        }
    }
    let bad = set(Props::from_wire([
        ("catAxisVisible", "false"),
        ("minorUnit", "0"),
    ]));
    assert_eq!(
        file.apply_with(&bad, &options).unwrap_err().code(),
        Code::InvalidValue
    );
}

#[test]
fn clearing_excel_bounds_titles_and_visibility_restores_the_source_markup() {
    use litchi_ops::{PropValue::Null, props};
    let f = excel();
    let path = "/Sheet1/chart[1]/axis[2]";
    let changed = f
        .set(
            path,
            props! {
                Key::wire("title") => "Amount",
                Key::wire("min") => 1,
                Key::wire("max") => 32,
                Key::wire("visible") => false
            },
        )
        .unwrap();
    let back = changed
        .set(
            path,
            props! {
                Key::wire("visible") => true,
                Key::wire("max") => Null,
                Key::wire("min") => Null,
                Key::wire("title") => Null
            },
        )
        .unwrap();
    assert_eq!(source::xml(&back), source::xml(&f));
}

#[test]
fn source_linked_number_format_becomes_explicit_even_when_the_codes_match() {
    let linked = source::alter(&excel(), source::PART, |s| {
        let labels = "<cx:majorGridlines /><cx:tickLabels />";
        let fmt = r#"<cx:numFmt formatCode="0.00" sourceLinked="1"/>"#;
        s.replace(labels, &format!("{labels}{fmt}"))
    });
    let change = set(Props::from_wire([("axisNumFmt", "0.00")]));
    let updated = linked.apply(&change).unwrap();
    assert!(source::xml(updated.file()).contains(r#"sourceLinked="0""#));
    assert!(!updated.file().apply(&change).unwrap().value().changed);
}

fn check_warnings(file: &File, path: &str) {
    let options = Options::new().unsupported(Unsupported::Warn);
    for (target, good, bad) in [
        (
            path.to_owned(),
            ("axisVisible", "true"),
            ("CaTAxisVisible", "false"),
        ),
        (
            path.to_owned(),
            ("catAxisVisible", "false"),
            ("AxISVisible", "true"),
        ),
        (
            format!("{path}/axis[1]"),
            ("visible", "true"),
            ("MiNOrUnit", "3"),
        ),
    ] {
        let mut item = set(Props::from_wire([good, bad]));
        item.path = Some(target.into());
        assert_eq!(
            file.apply(&item).unwrap_err().code(),
            Code::UnsupportedProperty
        );
        let edit = file.apply_with(&item, &options).unwrap();
        assert_eq!(edit.value().warnings[0].property_wire(), Some(bad.0));
        assert_eq!(axis(edit.file(), path, "catAxisVisible"), good.1);
    }
}

#[test]
fn linked_value_title_does_not_block_the_category_title() {
    let linked = source::alter(&excel(), source::PART, |s| {
        let title = "<cx:title><cx:tx><cx:txData><cx:f>Sheet1!A1</cx:f><cx:v>Cost</cx:v></cx:txData></cx:tx></cx:title>";
        s.replace(
            "<cx:majorGridlines />",
            &format!("{title}<cx:majorGridlines />"),
        )
    });
    let options = Options::new().unsupported(Unsupported::Warn);
    for fields in [
        [("catTitle", "Year"), ("vTitle", "Amount")],
        [("vTitle", "Amount"), ("catTitle", "Year")],
    ] {
        let item = set(Props::from_wire(fields));
        let edit = linked.apply_with(&item, &options).unwrap();
        assert_eq!(edit.value().warnings.len(), 1);
        assert_eq!(edit.value().warnings[0].property_wire(), Some("vTitle"));
        assert_eq!(read(edit.file(), "catTitle"), "Year");
        assert!(source::xml(edit.file()).contains("<cx:f>Sheet1!A1</cx:f>"));
    }
    let item = set(Props::from_wire([
        ("axisMin", "1"),
        ("AxisFONT", "12:112233"),
    ]));
    let edit = linked.apply_with(&item, &options).unwrap();
    assert_eq!(edit.value().warnings[0].property_wire(), Some("AxisFONT"));
    assert_eq!(read(edit.file(), "axisMin"), "1");
}

#[test]
fn display_units_do_not_hide_the_value_axis() {
    let file = source::alter(&excel(), source::PART, |s| {
        let title = "<cx:title><cx:tx><cx:txData><cx:v>Cost</cx:v></cx:txData></cx:tx></cx:title>";
        s.replace(
            "<cx:valScaling /><cx:majorGridlines /><cx:tickLabels />",
            &format!(
                r#"<cx:valScaling max="9000"/>{title}<cx:units unit="thousands"/><cx:minorGridlines/><cx:tickLabels/><cx:numFmt formatCode="0.0"/>"#
            ),
        )
    });
    let path = "/Sheet1/chart[1]/axis[2]";
    for (key, value) in [
        ("title", "Cost"),
        ("max", "9000"),
        ("format", "0.0"),
        ("majorGridlines", "false"),
        ("minorGridlines", "true"),
    ] {
        assert_eq!(axis(&file, path, key), value);
    }
    let plain = file
        .set(
            path,
            litchi_ops::props! {
                Key::wire("title") => "none",
                Key::wire("minorGridlines") => false
            },
        )
        .unwrap();
    let xml = source::xml(&plain);
    assert!(!xml.contains("Cost") && !xml.contains("minorGridlines"));
    assert!(xml.contains(r#"<cx:units unit="thousands"/>"#));
}

#[test]
fn a_new_axis_font_reaches_the_tick_labels_and_keeps_the_color_of_the_title() {
    let file = source::alter(&excel(), source::PART, |s| {
        let run = r#"<a:r><a:rPr sz="1400"><a:solidFill><a:schemeClr val="accent2"/></a:solidFill></a:rPr><a:t>Cost</a:t></a:r>"#;
        let labels = r#"<cx:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz="900"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:defRPr></a:pPr></a:p></cx:txPr>"#;
        s.replace("<cx:tickLabels />", &format!("<cx:tickLabels />{labels}")).replace(
            "<cx:valScaling />",
            &format!("<cx:valScaling /><cx:title><cx:tx><cx:rich><a:bodyPr/><a:p>{run}</a:p></cx:rich></cx:tx></cx:title>"),
        )
    });
    let edit = file
        .apply(&set(Props::from_wire([("axisFont", "12")])))
        .unwrap();
    let xml = source::xml(edit.file());
    assert!(xml.contains(r#"<a:rPr sz="1200"><a:solidFill><a:schemeClr val="accent2"/>"#));
    assert_eq!(
        xml.matches(r#"<a:defRPr sz="1200"><a:solidFill><a:schemeClr val="tx1"/>"#)
            .count(),
        2
    );
    // Office takes the font of the tick labels from here.
    assert_eq!(
        xml.matches(r#"<a:endParaRPr sz="1200"><a:solidFill><a:schemeClr val="tx1"/>"#)
            .count(),
        2
    );
}

#[test]
fn the_percentage_axis_of_a_pareto_chart_takes_the_axis_font() {
    let node = NewNode::wire("chart")
        .prop(Key::wire("chartType"), "pareto")
        .prop(Key::wire("data"), "A:10,20,30");
    let file = create(FileFormat::Xlsx)
        .unwrap()
        .add("/Sheet1", node)
        .unwrap()
        .file;
    // The comment keeps the chart from being rebuilt.
    let file = source::alter(&file, source::PART, |s| {
        s.replace("<cx:plotArea>", "<!-- kept --><cx:plotArea>")
    });
    let change = set(Props::from_wire([("axisFont", "12:112233:Arial")]));
    let edit = file.apply(&change).unwrap();
    assert_eq!(read(edit.file(), "axisFont"), "12:112233:Arial");
    assert!(!edit.file().apply(&change).unwrap().value().changed);
}
