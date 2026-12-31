//! Workbook charts belong to the field that refers to their storage.
#![cfg(feature = "doc")]

use litchi_ops::{
    BatchItem, BatchMode, Code, File, ItemResult, Props,
    batch::{Options, Unsupported},
    open_bytes,
};

const EXCEL: &[u8] =
    include_bytes!("../../../test-data/microsoft-office/word/word-visual-objects.doc");
const GRAPH: &[u8] = include_bytes!("../../../test-data/ole/doc/objects/graph.doc");
const TABLE: &str = "/body/tbl[1]/tr[1]/tc[1]/p[1]/ole[1]/chart[1]";
const CHART: &str = "/body/p[9]/ole[1]/chart[1]";

fn property(file: &File, path: &str, name: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == name)
        .unwrap()
        .value()
        .to_string()
}

#[test]
fn a_chart_sheet_and_a_worksheet_in_the_same_doc() {
    let blank = litchi_ops::create(litchi_core::FileFormat::Doc).unwrap();
    for kind in ["chart", "series", "axis"] {
        assert_eq!(blank.query(kind).unwrap().count(), 0);
    }
    let file = open_bytes(EXCEL.to_vec()).unwrap();
    assert_eq!(file.query("ole").unwrap().count(), 2);
    assert_eq!(file.query("chart").unwrap().count(), 1);
    assert_eq!(file.query("axis").unwrap().count(), 0);
    assert_eq!(property(&file, CHART, "chartType"), "doughnut");
    assert_eq!(property(&file, CHART, "seriesCount"), "1");
    let path = format!("{CHART}/series[1]");
    assert_eq!(property(&file, &path, "name"), "Sales");
    assert_eq!(property(&file, &path, "values"), "8.2,3.2,1.4,1.2");
    assert_eq!(
        property(&file, &path, "categories"),
        "1st Qtr,2nd Qtr,3rd Qtr,4th Qtr"
    );
    assert_eq!(
        file.dump()
            .unwrap()
            .warnings()
            .iter()
            .filter(|w| w.message().contains("OLE objects"))
            .count(),
        1
    );
    assert!(file.to_bytes().unwrap() == EXCEL);
}

#[test]
fn graph_series_and_axes_keep_their_owning_paths() {
    let file = open_bytes(GRAPH.to_vec()).unwrap();
    assert_eq!(property(&file, TABLE, "title"), "Territory sales");
    assert_eq!(property(&file, TABLE, "chartType"), "bar");
    assert_eq!(
        property(&file, &format!("{TABLE}/axis[@role=value]"), "role"),
        "value"
    );
    let mut paths = Vec::new();
    for hit in file.query("chart > series").unwrap() {
        let path = hit.unwrap().path().to_string();
        assert_eq!(property(&file, &path, "categories"), "North,South,West");
        let (name, values) = if path.ends_with("series[1]") {
            ("Actual", "5.5,3,7.25")
        } else {
            ("Budget", "4,4,6")
        };
        assert_eq!(property(&file, &path, "name"), name);
        assert_eq!(property(&file, &path, "values"), values);
        paths.push(path);
    }
    for owner in [
        TABLE.to_owned(),
        "/header[2]/p[1]/ole[1]/chart[1]".to_owned(),
        "/comments/comment[1]/p[1]/ole[1]/chart[1]".to_owned(),
    ] {
        assert!(paths.contains(&format!("{owner}/series[2]")));
    }
    assert_eq!(file.query("axis").unwrap().count(), paths.len());
    assert!(file.to_bytes().unwrap() == GRAPH);
}

#[test]
fn chart_reads_and_read_only_warnings_observe_the_batch_revision() {
    let file = open_bytes(EXCEL.to_vec()).unwrap();
    let mut get = BatchItem::new("get");
    get.path = Some(CHART.into());
    let mut set = BatchItem::new("set");
    set.path = get.path.clone();
    set.props = Some(Props::from_wire([("TiTle", "New")]));
    let mut remove = BatchItem::new("remove");
    remove.path = Some("/body/p[9]/ole[1]".into());
    let items = [get, set, remove];
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
        let commit = file.batch_with(&items, &options).unwrap();
        let [
            ItemResult::Read(read),
            ItemResult::Applied(item),
            ItemResult::Applied(_),
        ] = &commit.value()[..]
        else {
            panic!("expected read, warning and removal")
        };
        assert!(read.json().contains("doughnut"));
        assert_eq!(item.warnings[0].code(), Code::UnsupportedProperty);
        assert_eq!(item.warnings[0].property_wire(), Some("TiTle"));
        assert_eq!(commit.file().query("chart").unwrap().count(), 0);
        let restored = commit.patch().inverse().apply(commit.file()).unwrap();
        assert!(restored.to_bytes().unwrap() == EXCEL);
    }
}
