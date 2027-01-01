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

/// Rebuild a document with one of its streams changed.
fn edit_stream(source: &[u8], path: &[&str], edit: impl Fn(&mut Vec<u8>)) -> Vec<u8> {
    let mut ole = litchi_cfb::OleFile::open_slice(source, Default::default()).unwrap();
    let mut writer = litchi_cfb::OleWriter::new();
    for entry in ole.list_streams() {
        let names: Vec<_> = entry.iter().map(String::as_str).collect();
        let mut data = ole.open_stream(&names).unwrap();
        if names == path {
            edit(&mut data);
        }
        writer.create_stream(&names, &data).unwrap();
    }
    let mut out = std::io::Cursor::new(Vec::new());
    writer.write_to(&mut out).unwrap();
    out.into_inner()
}

#[test]
fn trendlines_and_error_bars_are_not_series() {
    const BOOK: &[u8] =
        include_bytes!("../../../test-data/microsoft-office/excel/excel-chart-families.xls");
    let mut book = litchi_cfb::OleFile::open_slice(BOOK, Default::default())
        .unwrap()
        .open_stream(&["Workbook"])
        .unwrap();
    // Put the line chart of the first worksheet in place of the last sheet, as
    // a chart sheet of its own.
    let start = book
        .windows(8)
        .position(|w| w == [0x09, 0x08, 0x10, 0, 0, 0x06, 0x20, 0])
        .unwrap();
    let mut end = start;
    while book[end..end + 4] != [0x0A, 0, 0, 0] {
        end += 4 + usize::from(u16::from_le_bytes([book[end + 2], book[end + 3]]));
    }
    let chart = book[start..end + 4].to_vec();
    let name = book.windows(9).position(|w| w == b"Combo_013").unwrap();
    let sheet = u32::from_le_bytes(book[name - 8..name - 4].try_into().unwrap());
    book[name - 3] = 2;
    book.truncate(sheet as usize);
    book.extend(chart);
    let bytes = edit_stream(EXCEL, &["ObjectPool", "_1853584157", "Workbook"], |data| {
        data.clone_from(&book);
    });
    let file = open_bytes(bytes).unwrap();
    assert_eq!(property(&file, CHART, "chartType"), "line");
    assert_eq!(property(&file, CHART, "seriesCount"), "3");
    assert_eq!(file.query("series").unwrap().count(), 3);
    for i in 1..=3 {
        property(&file, &format!("{CHART}/series[{i}]"), "values");
    }
    assert!(file.get(&format!("{CHART}/series[4]")).is_err());
}

#[test]
fn an_unreadable_chart_leaves_the_others_listed() {
    let whole = open_bytes(GRAPH.to_vec()).unwrap();
    let charts = whole.query("chart").unwrap().count();
    let series = whole.query("series").unwrap().count();
    let bytes = edit_stream(GRAPH, &["ObjectPool", "_1860262976", "Workbook"], |data| {
        data.truncate(data.len() / 2)
    });
    let file = open_bytes(bytes).unwrap();
    let mut unreadable = Vec::new();
    for hit in file.query("chart").unwrap() {
        let hit = hit.unwrap();
        if hit.view().format().unwrap().count() == 0 {
            unreadable.push(hit.path().to_string());
        }
    }
    assert_eq!(file.query("chart").unwrap().count(), charts);
    assert_eq!(file.query("series").unwrap().count(), series - 2);
    let [path] = &unreadable[..] else {
        panic!("expected one unreadable chart, found {unreadable:?}")
    };
    assert_eq!(file.get(path).err().unwrap().code(), Code::CorruptFile);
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
        ] = commit.value()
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

#[test]
fn charts_of_workbooks_with_only_the_very_hidden_flag_are_read() {
    let mut source = EXCEL.to_vec();
    let windows: Vec<usize> = source
        .windows(4)
        .enumerate()
        .filter_map(|(at, w)| (w == [0x3d, 0, 18, 0]).then_some(at + 12))
        .collect();
    assert!(!windows.is_empty());
    for at in windows {
        source[at] = source[at] & !1 | 4;
    }
    let file = open_bytes(source).unwrap();
    assert_eq!(property(&file, CHART, "chartType"), "doughnut");
}
