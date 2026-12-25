//! What a chart edit does to the rest of the package: parts,
//! relationships, undo, batches, and what it leaves alone.

use litchi_ops::BatchMode;
use litchi_ops::batch::{Options, SourceLimits, Unsupported, from_bytes};

use super::*;

const PNG: &str = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGP4z8DwHwAFAAH/q842iQAAAABJRU5ErkJggg==";

fn add(file: &File, list: Pairs<'_>) -> File {
    run(file, &Add("/Sheet1", "chart", list)).unwrap()
}

/// The parts whose bytes differ, with the ones only one side has.
fn changed(before: &File, after: &File) -> Vec<String> {
    let (left, right) = (parts(before), parts(after));
    let mut names: Vec<_> = left.keys().chain(right.keys()).cloned().collect();
    names.sort();
    names.dedup();
    names.retain(|name| left.get(name) != right.get(name));
    names
}

#[test]
fn a_chart_uses_the_drawing_its_sheet_has() {
    let plain = book(FileFormat::Xlsb);
    let first = add(&plain, &[DATA]);
    assert_eq!(
        changed(&plain, &first),
        [
            "/xl/charts/chart1.xml",
            "/xl/drawings/drawing1.xml",
            "/xl/worksheets/sheet1.bin"
        ]
    );
    let second = add(&first, &[DATA, ("title", "Two")]);
    assert_eq!(
        changed(&first, &second),
        ["/xl/charts/chart2.xml", "/xl/drawings/drawing1.xml"]
    );

    let (x, b) = both();
    let (_, shared) = twins(
        x,
        b,
        &[
            Add("/Sheet1", "picture", &[("src", PNG), ("anchor", "F1:G3")]),
            Add("/Sheet1", "shape", &[("text", "Hi"), ("anchor", "F5:G7")]),
            Add(
                "/Sheet1/A1",
                "comment",
                &[("text", "Note"), ("author", "A")],
            ),
            Add("/Sheet1", "chart", &[DATA]),
        ],
    );
    for kind in ["chart", "picture", "shape", "comment"] {
        assert_eq!(shared.query(kind).unwrap().count(), 1, "{kind}");
    }
    let removed = run(&shared, &Remove("/Sheet1/chart[1]")).unwrap();
    assert!(!parts(&removed).keys().any(|name| name.contains("chart")));
    for kind in ["picture", "shape", "comment"] {
        assert_eq!(removed.query(kind).unwrap().count(), 1, "{kind}");
    }
}

#[test]
fn removing_charts_leaves_no_parts() {
    let plain = book(FileFormat::Xlsb);
    let list = [("chartType", "funnel"), ("data", "A:3,2,1")];
    let two = add(&add(&plain, &[DATA]), &list);
    let one = run(&two, &Remove("/Sheet1/chart[1]")).unwrap();
    assert!(!parts(&one).contains_key("/xl/charts/chart1.xml"));
    assert_eq!(one.query("chart").unwrap().count(), 1);
    let none = run(&one, &Remove("/Sheet1/chart[1]")).unwrap();
    assert!(!parts(&none).keys().any(|name| name.contains("/charts/")));
    let error = none.remove("/Sheet1/chart[1]").unwrap_err();
    assert_eq!(error.code(), Code::PathNotFound);
}

#[test]
fn undo_restores_the_exact_package() {
    let plain = book(FileFormat::Xlsb);
    let chart = add(&plain, &[DATA]);
    for (before, json) in [
        (
            &plain,
            r#"{"command":"add","parent":"/Sheet1","type":"chart","props":{"data":"A:1,2"}}"#,
        ),
        (&chart, r#"{"command":"remove","path":"/Sheet1/chart[1]"}"#),
        (
            &chart,
            r#"{"command":"set","path":"/Sheet1/chart[1]","props":{"title":"T","x":"9"}}"#,
        ),
        (
            &chart,
            r#"{"command":"add","parent":"/Sheet1/chart[1]","type":"series","props":{"values":"7,8,9"}}"#,
        ),
    ] {
        let done = batch(before, &format!("[{json}]"), &Options::new()).unwrap();
        assert!(!changed(before, done.file()).is_empty(), "{json}");
        let back = done.patch().inverse().apply(done.file()).unwrap();
        assert!(
            back.to_bytes().unwrap() == before.to_bytes().unwrap(),
            "{json}"
        );
    }
}

#[test]
fn a_set_changes_only_its_part_and_equal_values_change_nothing() {
    let file = add(&book(FileFormat::Xlsb), &[DATA, ("title", "T")]);
    let titled = run(&file, &Set("/Sheet1/chart[1]", &[("title", "U")])).unwrap();
    assert_eq!(changed(&file, &titled), ["/xl/charts/chart1.xml"]);
    let moved = run(&file, &Set("/Sheet1/chart[1]", &[("y", "9")])).unwrap();
    assert_eq!(changed(&file, &moved), ["/xl/drawings/drawing1.xml"]);
    for (path, list) in [
        ("/Sheet1/chart[1]", &[("title", "T"), ("x", "0")][..]),
        ("/Sheet1/chart[1]/series[1]", &[("name", "A")]),
    ] {
        let same = file.set(path, pairs(list)).unwrap();
        assert!(
            same.to_bytes().unwrap() == file.to_bytes().unwrap(),
            "{path}"
        );
    }
}

fn batch(
    file: &File,
    json: &str,
    options: &Options,
) -> litchi_ops::Result<litchi_ops::BatchCommit> {
    let items = from_bytes(json.as_bytes(), &SourceLimits::default()).unwrap();
    file.batch_with(items, options)
}

#[test]
fn unsupported_keys_are_skipped_by_their_own_name() {
    let file = add(&book(FileFormat::Xlsb), &[DATA]);
    let json = r#"[
        {"command":"add","parent":"/Sheet1","type":"chart",
         "props":{"data":"A:1,2","NoSuchKey":"1","title":"Kept"}},
        {"command":"set","path":"/Sheet1/chart[1]",
         "props":{"title":"Set","holeSize":"40"}},
        {"command":"set","path":"/Sheet1/chart[1]/series[1]",
         "props":{"name":"Named","Other":"40"}}]"#;
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
        let done = batch(&file, json, &options).unwrap();
        let skipped: Vec<_> = done
            .value()
            .iter()
            .flat_map(|item| match item {
                litchi_ops::ItemResult::Applied(applied) => applied
                    .warnings
                    .iter()
                    .filter_map(|w| w.property_wire().map(str::to_owned))
                    .collect::<Vec<_>>(),
                other => panic!("{other:?}"),
            })
            .collect();
        assert_eq!(skipped, ["NoSuchKey", "holeSize", "Other"]);
        let after = done.into_file();
        let title = |path: &str| {
            let node = after.get(path).unwrap();
            let mut format = node.view().format().unwrap();
            format
                .find(|prop| prop.key() == "title")
                .map(|prop| prop.value().to_string())
        };
        assert_eq!(title("/Sheet1/chart[1]").as_deref(), Some("Set"));
        assert_eq!(title("/Sheet1/chart[2]").as_deref(), Some("Kept"));
    }
}

#[test]
fn a_batch_that_returns_to_the_start_changes_nothing() {
    let file = add(&book(FileFormat::Xlsb), &[DATA, ("title", "A")]);
    let json = r#"[
        {"command":"set","path":"/Sheet1/chart[1]","props":{"title":"B"}},
        {"command":"set","path":"/Sheet1/chart[1]","props":{"title":"A"}}]"#;
    let done = batch(&file, json, &Options::new()).unwrap();
    assert!(changed(&file, &done.into_file()).is_empty());
}

#[test]
fn charts_need_a_worksheet() {
    let bytes =
        std::fs::read("../../test-data/microsoft-office/excel/excel-values-formulas-chart.xlsb")
            .unwrap();
    let file = open_bytes(bytes).unwrap();
    let error = file
        .add("/", NewNode::wire("chart").prop(Key::wire("data"), "A:1"))
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedType);
    let sheets = file.query("sheet").unwrap().count();
    let refused = (1..=sheets)
        .filter_map(|sheet| {
            let parent = format!("/sheet[{sheet}]");
            let node = NewNode::wire("chart").prop(Key::wire("data"), "A:1");
            file.add(parent.as_str(), node).err()
        })
        .map(|error| error.code())
        .collect::<Vec<_>>();
    assert_eq!(refused, [Code::UnsupportedType]);
}

/// New charts that follow each other share one edit. The file, the paths,
/// the warnings and the refusals are those of the single commands.
#[test]
fn charts_added_in_a_row_equal_single_adds() {
    let mut start = book(FileFormat::Xlsb);
    start = run(&start, &Add("/", "sheet", &[("name", "Next")])).unwrap();
    start = add(&start, &[DATA]);
    let item = |parent: &str, props: &str| {
        format!(r#"{{"command":"add","parent":"{parent}","type":"chart","props":{{{props}}}}}"#)
    };
    let items = [
        item("/Sheet1", r#""dataRange":"A1:C5","title":"One""#),
        item("/Next", r#""data":"A:1,2","chartType":"pie""#),
        item("/Sheet1", r#""data":"A:1,2","chartType":"funnel""#),
        // An option that this chart type does not use gives a warning.
        item(
            "/Sheet1",
            r#""data":"A:1,2","chartType":"column","smooth":"true""#,
        ),
        r#"{"command":"set","path":"/Sheet1/chart[3]","props":{"title":"Set"}}"#.to_owned(),
        r#"{"command":"add","parent":"/Sheet1","type":"shape","props":{"text":"S"}}"#.to_owned(),
        item("/Sheet1", r#""data":"B:3","name":"Named","x":"4""#),
        r#"{"command":"remove","path":"/Sheet1/chart[1]"}"#.to_owned(),
        item("/Sheet1", r#""data":"C:3""#),
        item("/Next", r#""data":"D:3""#),
    ];
    let mut single = start.clone();
    let mut paths = Vec::new();
    for item in &items {
        let done = batch(&single, &format!("[{item}]"), &Options::new()).unwrap();
        paths.push(format!("{:?}", done.value()));
        single = done.into_file();
    }
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let options = Options::new().mode(mode);
        let done = batch(&start, &format!("[{}]", items.join(",")), &options).unwrap();
        for (index, (result, path)) in done.value().iter().zip(&paths).enumerate() {
            let result =
                format!("{result:?}").replace(&format!("item: Some({index})"), "item: Some(0)");
            assert_eq!(&format!("[{result}]"), path, "{index}");
        }
        assert_eq!(changed(&single, done.file()), [""; 0]);
        let back = done.patch().inverse().apply(done.file()).unwrap();
        assert!(back.to_bytes().unwrap() == start.to_bytes().unwrap());
    }

    // A refusal names its item, also between charts that are fine.
    let bad = item("/Sheet1", r#""chartType":"nonsense","data":"A:1""#);
    let list = format!("[{},{},{bad},{}]", items[0], items[1], items[2]);
    let error = batch(&start, &list, &Options::new()).unwrap_err();
    assert_eq!(error.item(), Some(2));
}
