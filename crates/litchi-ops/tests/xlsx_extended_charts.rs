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
