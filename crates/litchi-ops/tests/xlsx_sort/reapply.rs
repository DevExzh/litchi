//! Sort state, filtered records and cached formula keys.
use super::*;

const ROWS: &str = r#"<row r="1"><c r="A1"><v>3</v></c></row><row r="2"><c r="A2"><v>1</v></c></row><row r="3"><c r="A3"><v>2</v></c></row>"#;

#[test]
fn sort_again_after_edit_and_in_one_batch() {
    for path in ["/Sheet1", "/Sheet1/A1:A3"] {
        let file = sheet(ROWS, "");
        let mut change = BatchItem::new("set");
        change.path = Some("/Sheet1/A1".into());
        change.props = Some(Props::new().with(Key::wire("value"), 50));
        let list = [set(path, "A"), change, set(path, "A")];
        let batch = file.batch(&list, BatchMode::Atomic).unwrap();
        let mut single = file.clone();
        for item in &list {
            single = single.apply(item).unwrap().into_file();
        }
        for sorted in [batch.file(), &single] {
            assert_eq!(read(sorted, "/Sheet1/A1", "value").as_deref(), Some("2"));
            assert_eq!(read(sorted, "/Sheet1/A3", "value").as_deref(), Some("50"));
            let bytes = sorted.to_bytes().unwrap();
            assert_eq!(
                sorted
                    .apply(set(path, "A:asc"))
                    .unwrap()
                    .file()
                    .to_bytes()
                    .unwrap(),
                bytes
            );
        }
    }
}

#[test]
fn reapply_table_sort_after_edit() {
    let file = litchi_ops::open(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/microsoft-office/excel/excel-visual-analytics.xlsx"
    ))
    .unwrap();
    let path = "/Sheet1/A2:F9";
    let sorted = file.apply(set(path, "D")).unwrap().into_file();
    let changed = sorted
        .set("/Sheet1/D2", props! {Key::wire("value")=>9999999})
        .unwrap();
    let after = changed.apply(set(path, "D")).unwrap();
    assert_eq!(
        read(after.file(), "/Sheet1/D9", "value").as_deref(),
        Some("30")
    );
    assert_eq!(
        read(after.file(), "/Sheet1/D8", "value").as_deref(),
        Some("9999999")
    );
    let err = file.apply(set("/Sheet1", "D")).unwrap_err();
    assert!(err.message().contains("A2:F9"), "{err}");
}

#[test]
fn hidden_records_never_move_or_supply_sort_keys() {
    let rows = r#"<row r="1"><c r="A1" t="str"><v>Header</v></c></row>
    <row r="2"><c r="A2"><v>3</v></c><c r="F2"><v>10</v></c></row>
    <row r="3" hidden="1"><c r="A3"><f>1</f></c></row>
    <row r="4"><c r="A4"><v>2</v></c><c r="F4"><v>11</v></c></row>"#;
    let f = sheet(
        rows,
        r#"<autoFilter ref="A1:B4"><filterColumn colId="0"><filters><filter val="2"/><filter val="3"/></filters></filterColumn></autoFilter>"#,
    );
    for path in ["/Sheet1", "/Sheet1/A2:B4"] {
        let after = f.apply(set(path, "A")).unwrap();
        let result = after.file();
        assert_eq!(read(result, "/Sheet1/A2", "value").as_deref(), Some("2"));
        assert_eq!(read(result, "/Sheet1/A4", "value").as_deref(), Some("3"));
        let outside = if path == "/Sheet1" { "11" } else { "10" };
        assert_eq!(
            read(result, "/Sheet1/F2", "value").as_deref(),
            Some(outside)
        );
        assert!(xml(result).contains(r#"<row r="3" hidden="1"><c r="A3"><f>1</f></c></row>"#));
    }
}

#[test]
fn uncached_secondary_key_is_refused_by_cell_before_writing() {
    let f = sheet(
        &ROWS.replace("<v>1</v></c>", r#"<v>1</v></c><c r="B2"><f>A2*2</f></c>"#),
        "",
    );
    let item = set("/Sheet1", "A,B");
    let err = f.apply(&item).unwrap_err();
    assert_eq!(err.code(), Code::UnsupportedProperty);
    assert_eq!(err.property_wire(), Some("SoRt"));
    assert!(
        err.message().contains("B2") && err.message().contains("Recalculate"),
        "{err}"
    );
    let mut mixed = item;
    mixed.props.as_mut().unwrap().push(Key::wire("zoom"), 143);
    let opts = Options::new().unsupported(Unsupported::Warn);
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let batch = f.batch_with([&mixed], &opts.mode(mode)).unwrap();
        let ItemResult::Applied(a) = &batch.value()[0] else {
            panic!("expected warning")
        };
        assert_eq!(a.warnings[0].property_wire(), Some("SoRt"));
        assert_eq!(
            read(batch.file(), "/Sheet1", "zoom").as_deref(),
            Some("143")
        );
        assert_eq!(
            read(batch.file(), "/Sheet1/A1", "value").as_deref(),
            Some("3")
        );
        assert!(!xml(batch.file()).contains("sortState"));
    }
}

#[test]
fn clear_or_replace_an_unmodelled_sort() {
    for state in [
        r#"<sortState caseSensitive="1"><sortCondition ref="A1:A3"/></sortState>"#,
        r#"<sortState ref="A1:A3" caseSensitive="1"><sortCondition ref="A1:A3"/></sortState>"#,
        r#"<sortState ref="A1:A3"><sortCondition customList="3,1,2" ref="A1:A3"/></sortState>"#,
        r#"<sortState ref="A1:A3"><sortCondition sortBy="cellColor" dxfId="1" ref="A1:A3"/></sortState>"#,
    ] {
        let original = sheet(ROWS, state);
        for clear in ["", "none"] {
            let cleared = original.apply(set("/Sheet1", clear)).unwrap();
            assert!(!xml(cleared.file()).contains("sortState"));
            assert_eq!(
                read(cleared.file(), "/Sheet1/A1", "value").as_deref(),
                Some("3")
            );
        }
        let sorted = original.apply(set("/Sheet1", "A")).unwrap();
        assert_eq!(
            read(sorted.file(), "/Sheet1/A1", "value").as_deref(),
            Some("1")
        );
    }
}

#[test]
fn iso_dates_and_accents() {
    let data = r#"<row r="1"><c r="A1" t="str"><v>Ä</v></c></row>
    <row r="2"><c r="A2"><v>50000</v></c></row>
    <row r="3"><c r="A3" t="str"><v>ac</v></c></row>
    <row r="4"><c r="A4" t="d"><v>2020-05-01</v></c></row>
    <row r="5"><c r="A5" t="str"><v>A</v></c></row>"#;
    let sorted = sheet(data, "").apply(set("/Sheet1", "A")).unwrap();
    let vals: Vec<_> = (1..=5)
        .map(|r| read(sorted.file(), &format!("/Sheet1/A{r}"), "value").unwrap())
        .collect();
    assert_eq!(vals, ["2020-05-01", "50000", "A", "Ä", "ac"]);
}

#[test]
fn threaded_comment_and_note_move_together() {
    let f = litchi_ops::open(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/poi/test-data/spreadsheet/right-to-left.xlsx"
    ))
    .unwrap();
    let moved = f.apply(set("/sheet[1]", "A")).unwrap();
    let bytes = moved.file().to_bytes().unwrap();
    let package = OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
    for (name, needle) in [
        ("/xl/comments1.xml", r#"<comment ref="A2""#),
        (
            "/xl/threadedComments/threadedComment1.xml",
            r#"<threadedComment ref="A2""#,
        ),
        ("/xl/drawings/vmlDrawing1.vml", "<x:Row>1</x:Row>"),
        (
            "/xl/threadedComments/threadedComment2.xml",
            r#"<threadedComment ref="A3""#,
        ),
    ] {
        let part = package.get_part(&PackURI::new(name).unwrap()).unwrap();
        assert!(
            std::str::from_utf8(part.blob()).unwrap().contains(needle),
            "{name}"
        );
    }
    assert_eq!(
        moved
            .patch()
            .inverse()
            .apply(moved.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        f.to_bytes().unwrap()
    );
}
#[test]
fn sorting_iso_cells_preserves_untouched_dates_and_checks_moved_cells() {
    for (raw, expected) in [
        ("2024-3-5", Some("2024-03-05")),
        ("2024-03-05T14:30:60", None),
        ("2024-03-05T14:30:15+02:00", None),
        ("2024-03-05T14:30:15Z", Some("2024-03-05T14:30:15Z")),
    ] {
        let data = format!(
            r#"<row r="1"><c r="A1"><v>2</v></c><c r="B1" t="d"><v>{raw}</v></c></row><row r="2"><c r="A2"><v>1</v></c></row>"#
        );
        let f = sheet(&data, "");
        if expected != Some(raw) {
            let same = f
                .set(
                    "/Sheet1/B1",
                    Props::from_wire([("type", "date"), ("value", raw)]),
                )
                .unwrap();
            assert_eq!(same.to_bytes().unwrap(), f.to_bytes().unwrap());
        }
        let untouched = f
            .set("/Sheet1/A1", Props::from_wire([("value", 3)]))
            .unwrap();
        assert_eq!(
            read(&untouched, "/Sheet1/B1", "value").as_deref(),
            Some(raw)
        );
        let sorted = f.apply(set("/Sheet1", "A asc"));
        if let Some(text) = expected {
            assert_eq!(
                read(sorted.unwrap().file(), "/Sheet1/B2", "value").as_deref(),
                Some(text)
            );
        } else {
            assert_eq!(sorted.unwrap_err().property_wire(), Some("SoRt"));
        }
    }
}
