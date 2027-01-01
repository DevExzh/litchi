//! Area and title formatting of extended worksheet charts.
#![cfg(feature = "xlsx")]

use litchi_core::FileFormat;
use litchi_ops::{BatchItem, BatchMode, Code, File, Key, NewNode, Props, create, open_bytes};

const PATH: &str = "/Sheet1/chart[1]";

fn read(file: &File, key: &str) -> String {
    file.get(PATH)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|prop| prop.key() == key)
        .unwrap()
        .value()
        .to_string()
}

fn set(props: Props<'static>) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(PATH.into());
    item.props = Some(props);
    item
}

#[test]
fn paints_and_title_survive_rebuild_undo_and_replay() {
    let blank = create(FileFormat::Xlsx).unwrap();
    let fields = [
        ("chartareafill", "chartFill", "#AABBCCFF", "#AABBCC", "none"),
        (
            "plotareafill",
            "plotFill",
            "112233-445566:45",
            "112233-445566:45",
            "accent1",
        ),
        (
            "chartArea.border",
            "chartborder",
            "336699:2:dash",
            "336699:2:sysDash",
            "none",
        ),
        (
            "plotArea.border",
            "plotborder",
            "FF112233:0.75",
            "112233:0.75",
            "112233:2",
        ),
        ("title.font", "title.font", "Georgia", "Georgia", "Arial"),
        ("title.color", "title.color", "DDCCBB", "#DDCCBB", "112233"),
        ("title.size", "title.size", "12pt", "12pt", "20pt"),
        ("title.bold", "title.bold", "true", "true", "false"),
    ];
    for kind in [
        "histogram",
        "pareto",
        "boxWhisker",
        "waterfall",
        "funnel",
        "treemap",
        "sunburst",
    ] {
        let node = NewNode::wire("chart")
            .prop(Key::wire("chartType"), kind)
            .prop(Key::wire("data"), "A:1,2,3")
            .prop(Key::wire("title"), "Counts")
            .with_props(Props::from_wire(fields.map(|(k, _, a, _, _)| (k, a))))
            .unwrap();
        let bytes = blank.add("/Sheet1", node).unwrap().file.to_bytes().unwrap();
        let file = open_bytes(bytes.clone()).unwrap();
        let same = set(Props::from_wire(fields.map(|(_, k, _, v, _)| (k, v))));
        let other = set(Props::from_wire(
            fields.iter().rev().map(|&(_, k, _, _, b)| (k, b)),
        ));
        for (_, key, _, value, _) in fields {
            assert_eq!(read(&file, key), value, "{kind} {key}");
        }
        assert_eq!(file.query("chart[chartFill=#AABBCC]").unwrap().count(), 1);
        assert_eq!(file.apply(&same).unwrap().file().to_bytes().unwrap(), bytes);
        let change = file.apply(&other).unwrap();
        assert_eq!(read(change.file(), "chartborder"), "none");
        assert_eq!(
            change
                .patch()
                .inverse()
                .apply(change.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
        let dump = file.dump().unwrap();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let back = file.batch([&other, &same], mode).unwrap();
            let replay = blank.batch(dump.items(), mode).unwrap();
            for restored in [back.file(), replay.file()] {
                for (_, key, _, value, _) in fields {
                    assert_eq!(read(restored, key), value, "{kind} {key} {mode:?}");
                }
            }
        }
        assert_eq!(
            file.remove(PATH).unwrap().query("chart").unwrap().count(),
            0
        );
    }
}

#[test]
fn conflicting_aliases_are_refused_in_either_order() {
    let file = create(FileFormat::Xlsx)
        .unwrap()
        .add(
            "/Sheet1",
            NewNode::wire("chart")
                .prop(Key::wire("chartType"), "funnel")
                .prop(Key::wire("data"), "A:1,2"),
        )
        .unwrap()
        .file;
    for (a, b) in [
        ("chartFill", "chartareafill"),
        ("plotborder", "PlotArea.Border"),
        ("plotFill", "plotFill"),
    ] {
        for (first, last) in [(a, b), (b, a)] {
            let props = Props::from_wire([(first, "123456"), (last, "654321")]);
            assert_eq!(
                file.apply(set(props)).unwrap_err().code(),
                Code::InvalidArgument
            );
        }
    }
}

#[test]
fn warning_distinguishes_a_translucent_paint_from_a_bad_stroke() {
    use litchi_ops::batch::{Options, Unsupported};

    let file = create(FileFormat::Xlsx).unwrap();
    let options = Options::new().unsupported(Unsupported::Warn);
    let add = |border| {
        let mut item = BatchItem::new("add");
        item.parent = Some("/Sheet1".into());
        item.kind = Some("chart".into());
        item.props = Some(Props::from_wire([
            ("ChartFill", "123456"),
            ("PlotArea.Border", border),
            ("chartType", "funnel"),
            ("data", "A:3,2,1"),
        ]));
        file.apply_with(item, &options)
    };
    for border in ["#22334480:1", "80223344:1"] {
        let saved = add(border).unwrap();
        assert_eq!(read(saved.file(), "chartFill"), "#123456");
        assert_eq!(saved.value().warnings.len(), 1);
        assert_eq!(
            saved.value().warnings[0].property_wire(),
            Some("PlotArea.Border")
        );
    }
    assert_eq!(add("#22334480:-2").unwrap_err().code(), Code::InvalidValue);
}

#[path = "xlsx_extended_charts/axes.rs"]
mod axes;
#[path = "xlsx_extended_charts/dump.rs"]
mod dump;
#[path = "xlsx_extended_charts/source.rs"]
mod source;
#[cfg(all(feature = "pptx", feature = "docx", feature = "xlsb"))]
#[test]
fn chart_hosts_publish_the_border_reads() {
    use litchi_ops::capabilities::Capabilities;
    for format in [
        FileFormat::Pptx,
        FileFormat::Docx,
        FileFormat::Xlsx,
        FileFormat::Xlsb,
    ] {
        let chart = Capabilities::of(format).element_named("chart").unwrap();
        for key in ["chartborder", "plotborder"] {
            assert!(
                chart
                    .properties()
                    .any(|prop| prop.name() == key && prop.get()),
                "{format:?} {key}"
            );
        }
    }
}

#[test]
fn preset_applies_area_paints_without_overriding_explicit_aliases() {
    let blank = create(FileFormat::Xlsx).unwrap();
    let chart = || {
        NewNode::wire("chart")
            .prop(Key::wire("chartType"), "waterfall")
            .prop(Key::wire("data"), "Cash:4,-1,3")
            .prop(Key::wire("title"), "Sales")
    };
    let file = blank
        .add("/Sheet1", chart().prop(Key::wire("preset"), "dark"))
        .unwrap()
        .file;
    assert_eq!(read(&file, "chartFill"), "#1E1E1E");
    assert_eq!(read(&file, "plotFill"), "#2D2D2D");
    assert_eq!(read(&file, "chartborder"), "444444:0.5");
    assert_eq!(read(&file, "plotborder"), "none");
    for fields in [
        [("preset", "dark"), ("chartareafill", "112233")],
        [("chartareafill", "112233"), ("preset", "dark")],
    ] {
        let props = Props::from_wire(fields);
        let added = blank
            .add("/Sheet1", chart().with_props(props.clone()).unwrap())
            .unwrap();
        let edited = file.set(PATH, props.clone()).unwrap();
        for book in [&added.file, &edited] {
            assert_eq!(read(book, "chartFill"), "#112233");
            assert_eq!(read(book, "plotFill"), "#2D2D2D");
            assert!(!book.apply(set(props.clone())).unwrap().value().changed);
        }
    }
}

#[test]
fn preset_applies_area_paints_only_when_the_preset_can_be_replayed() {
    use litchi_ops::batch::{Options, Unsupported};
    let file = open_bytes(
        include_bytes!(
            "../../../test-data/libreoffice-core/chart2/qa/extras/data/xlsx/boxWhisker.xlsx"
        )
        .to_vec(),
    )
    .unwrap();
    for fields in [
        [("style.PRESET", "corporate"), ("chartFill", "112233")],
        [("chartFill", "112233"), ("style.PRESET", "corporate")],
    ] {
        let edited = file
            .apply_with(
                set(Props::from_wire(fields)),
                &Options::new().unsupported(Unsupported::Warn),
            )
            .unwrap();
        assert_eq!(edited.value().warnings.len(), 1);
        assert_eq!(
            edited.value().warnings[0].property_wire(),
            Some("style.PRESET")
        );
        assert_eq!(read(edited.file(), "chartFill"), "#112233");
    }
}

#[cfg(all(feature = "docx", feature = "pptx"))]
#[path = "xlsx_extended_charts/frames.rs"]
mod frames;
