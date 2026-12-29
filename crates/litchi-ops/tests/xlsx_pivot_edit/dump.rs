//! A replay can keep every displayed value and still lose its pivot.
use super::*;
use litchi_ops::{BatchItem, NewNode, Props};

fn report(rows: usize, formats: bool, sparse: bool) -> File {
    let mut fields = Props::new();
    for (c, title) in [
        ('A', "Region"),
        ('B', "Product"),
        ('C', "When"),
        ('D', "Qty"),
        ('E', "Amt"),
    ] {
        fields.push(Key::wire(format!("{c}1.value")), title);
    }
    for row in 2..=rows + 1 {
        fields.push(
            Key::wire(format!("A{row}.value")),
            if row % 2 == 0 { "East" } else { "West" },
        );
        if sparse && row > 4 {
            continue;
        }
        fields.push(Key::wire(format!("B{row}.value")), "Book");
        if formats {
            fields.push(Key::wire(format!("C{row}.numberformat")), "yyyy-mm-dd");
        }
        fields.push(Key::wire(format!("C{row}.type")), "date");
        fields.push(Key::wire(format!("C{row}.value")), "2024-01-02");
        fields.push(Key::wire(format!("D{row}.value")), 2);
        if formats {
            fields.push(Key::wire(format!("E{row}.numberformat")), "#,##0.00");
        }
        fields.push(Key::wire(format!("E{row}.value")), row as f64);
    }
    let mut block = BatchItem::new("import");
    block.kind = Some("cells".into());
    block.path = Some("/sheet[1]".into());
    block.props = Some(fields);
    let file = litchi_ops::create(FileFormat::Xlsx)
        .unwrap()
        .batch(&[block], BatchMode::Atomic)
        .unwrap()
        .into_file();
    let file = file
        .add(
            "/",
            NewNode::wire("sheet").prop(Key::wire("name"), "Report"),
        )
        .unwrap()
        .file;
    add_report(&file, "/Report", "First", rows)
}

fn add_report(file: &File, sheet: &str, name: &str, rows: usize) -> File {
    file.add(
        sheet,
        NewNode::wire("pivottable")
            .prop(Key::wire("source"), format!("Sheet1!A1:E{}", rows + 1))
            .prop(Key::wire("name"), name)
            .prop(Key::wire("position"), "B3")
            .prop(Key::wire("layout"), "tabular")
            .prop(Key::wire("repeatLabels"), true)
            .prop(Key::wire("rows"), "Region,Product")
            .prop(Key::wire("values"), "Amt:sum"),
    )
    .unwrap()
    .file
}

fn with_slicer(file: &File) -> File {
    file.add(
        "/Report",
        NewNode::wire("slicer")
            .prop(Key::wire("pivotTable"), "First")
            .prop(Key::wire("field"), "Region"),
    )
    .unwrap()
    .file
}

fn restored(file: &File, pivots: usize, views: usize, charts: usize) {
    restored_as(file, file, pivots, views, charts);
}

fn restored_as(file: &File, expected: &File, pivots: usize, views: usize, charts: usize) {
    let source = litchi_ops::open_bytes(file.to_bytes().unwrap()).unwrap();
    let dump = source.dump().unwrap();
    for (kind, count) in [("pivottable", pivots), ("slicer", views), ("chart", charts)] {
        assert_eq!(
            dump.items()
                .iter()
                .filter(|i| i.kind.as_deref() == Some(kind))
                .count(),
            count,
            "{kind}: {:?}",
            dump.warnings()
        );
    }
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = litchi_ops::create(FileFormat::Xlsx)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        assert!(
            !replay
                .value()
                .iter()
                .any(|r| matches!(r, ItemResult::Failed(_))),
            "{mode:?}"
        );
        let out = replay.into_file();
        assert_eq!(out.query("pivottable").unwrap().count(), pivots);
        assert_eq!(out.query("slicer").unwrap().count(), views);
        assert_eq!(out.query("chart").unwrap().count(), charts);
        assert_eq!(parts(&out, "/pivotCache/pivotCacheDefinition").len(), 1);
        assert_eq!(cells(&out, "B3:D8"), cells(expected, "B3:D8"));
        assert_eq!(
            prop(&out, "/Report/H4", "display"),
            prop(file, "/Report/H4", "display")
        );
    }
}

#[test]
fn formatted_amounts_and_dates_keep_the_report() {
    let f = report(12, true, false);
    restored(&f, 1, 0, 0);
}

#[test]
fn formatted_source_keeps_the_slicer() {
    restored(&with_slicer(&report(12, true, false)), 1, 1, 0);
}

#[test]
fn a_conservative_estimate_cannot_discard_a_report() {
    let f = report(600, false, false)
        .set("/Report/H4", props! {Key::wire("value")=>"outside"})
        .unwrap();
    restored(&f, 1, 0, 0);
    restored(&with_slicer(&f), 1, 1, 0);
}

#[test]
fn five_thousand_rows_keep_the_report() {
    let file = report(5000, true, true);
    restored(&file, 1, 0, 0);
    restored(&with_slicer(&file), 1, 1, 0);
}

#[test]
fn two_reports_on_one_cache_survive_beside_a_chart() {
    let f = report(12, true, false);
    let f = f
        .add("/", NewNode::wire("sheet").prop(Key::wire("name"), "Other"))
        .unwrap()
        .file;
    let f = add_report(&f, "/Other", "Second", 12);
    assert_eq!(parts(&f, "/pivotCache/pivotCacheDefinition").len(), 1);
    let f = f
        .add(
            "/Report",
            NewNode::wire("chart")
                .prop(Key::wire("chartType"), "funnel")
                .prop(Key::wire("data"), "A:3,2,1"),
        )
        .unwrap()
        .file;
    restored(&f, 2, 0, 1);
    restored(&with_slicer(&f), 2, 1, 1);
}

const REPORT: &str = "/xl/worksheets/sheet2.xml";

fn dated(epoch: bool, columns: bool, explicit: bool) -> File {
    let mut dates = Props::from_wire([("value", "2024-01-02"), ("type", "date")]);
    if explicit {
        dates.push(Key::wire("numberformat"), "dd/mm/yyyy");
    }
    let mut pivot = NewNode::wire("pivottable")
        .prop(Key::wire("source"), "Sheet1!A1:E6")
        .prop(Key::wire("name"), "First")
        .prop(Key::wire("position"), "B3")
        .prop(Key::wire("layout"), "tabular")
        .prop(Key::wire("repeatLabels"), true)
        .prop(Key::wire("rows"), if columns { "Region" } else { "When" })
        .prop(Key::wire("values"), "Price:sum");
    if columns {
        pivot = pivot.prop(Key::wire("columns"), "When");
    }
    sales()
        .set("/", Props::from_wire([("workbook.date1904", epoch)]))
        .unwrap()
        .set("/Sheet1/B1", Props::from_wire([("value", "When")]))
        .unwrap()
        .set("/Sheet1/B2:B6", dates)
        .unwrap()
        .add("/Report", pivot)
        .unwrap()
        .file
}

fn check_date_labels(slicer: bool, legacy: bool) {
    for epoch in [false, true] {
        for columns in [false, true] {
            for explicit in [false, true] {
                let file = dated(epoch, columns, explicit);
                let file = if slicer { with_slicer(&file) } else { file };
                let at = if columns { "C4" } else { "B4" };
                let serial = if epoch { "43831" } else { "45293" };
                assert_eq!(
                    prop(&file, &format!("/Report/{at}"), "display").unwrap(),
                    if explicit { "02/01/2024" } else { "2024-01-02" }
                );
                let saved = if legacy {
                    // Earlier writers emitted unstyled ISO labels, even for
                    // a source column with an explicit date format.
                    markup::edited(
                        &file,
                        &[(REPORT, &|xml| {
                            xml.replace(
                                &format!(r#"<c r="{at}" s="1"><v>{serial}</v>"#),
                                &format!(r#"<c r="{at}" t="d"><v>2024-01-02T00:00:00</v>"#),
                            )
                        })],
                    )
                } else {
                    file.clone()
                };
                restored_as(&saved, &file, 1, usize::from(slicer), 0);
            }
        }
    }
}

#[test]
fn formatted_date_labels_replay() {
    check_date_labels(false, false);
}

#[test]
fn formatted_date_labels_replay_with_slicers() {
    check_date_labels(true, false);
}

#[test]
fn legacy_iso_date_labels_replay() {
    check_date_labels(false, true);
}

#[test]
fn legacy_iso_date_labels_replay_with_slicers() {
    check_date_labels(true, true);
}

#[test]
fn changed_date_labels_keep_the_saved_cells_and_warning() {
    let file = dated(false, false, false)
        .set(
            "/Report/H1",
            Props::from_wire([("numberformat", "dd/mm/yyyy")]),
        )
        .unwrap();
    for file in [&file, &with_slicer(&file)] {
        for replacement in [
            r#"s="2"><v>45293"#,
            r#"s="1"><v>45294"#,
            r#"t="d"><v>2024-01-03T00:00:00"#,
        ] {
            let changed = markup::edited(
                file,
                &[(REPORT, &|xml| xml.replace(r#"s="1"><v>45293"#, replacement))],
            );
            let dump = changed.dump().unwrap();
            assert!(
                !dump
                    .items()
                    .iter()
                    .any(|i| matches!(i.kind.as_deref(), Some("pivottable" | "slicer")))
            );
            assert!(
                dump.items()
                    .iter()
                    .any(|i| i.path.as_deref() == Some("/sheet[2]/B4"))
            );
            assert!(
                dump.warnings()
                    .iter()
                    .any(|w| w.message().contains("pivot tables on /sheet[2]"))
            );
        }
    }
}
