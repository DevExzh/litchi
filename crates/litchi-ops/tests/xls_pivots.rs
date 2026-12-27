//! Excel's paired XML and binary copies should expose the same report.
#![cfg(feature = "xls")]

use litchi_ops::{OpenOptions, SourceMode};

#[test]
#[cfg(feature = "xlsx")]
fn excel_pivot_properties() {
    use std::collections::BTreeMap;
    let root = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/microsoft-office/excel");
    for mode in [SourceMode::Auto, SourceMode::Eager] {
        let options = OpenOptions::new().source_mode(mode);
        for stem in ["excel-pivot-controls", "excel-visual-analytics"] {
            let read = |ext: &str| {
                let file =
                    litchi_ops::open_with(root.join(format!("{stem}.{ext}")), &options).unwrap();
                let mut nodes = file.query("pivottable").unwrap();
                let path = nodes.next().unwrap().unwrap().positional_path().to_string();
                assert!(nodes.next().is_none());
                let props = file
                    .get(path.as_str())
                    .unwrap()
                    .view()
                    .format()
                    .unwrap()
                    .map(|p| (p.key().to_owned(), p.value().to_string()))
                    .collect::<BTreeMap<_, _>>();
                assert!(props.contains_key("source"));
                assert!(props.contains_key("rows"));
                assert!(props.contains_key("values"));
                props
            };
            let mut props = read("xls");
            for key in [
                "cacheIndex",
                "cacheFields",
                "cacheRecordCount",
                "cacheSaved",
                "sourceSheet",
                "sourceRange",
                "sourceName",
            ] {
                props.remove(key);
            }
            let mut twin = read("xlsx");
            // Cache identifiers are local to the workbook. The analytics
            // XLSX retained ID 5 whereas its BIFF copy uses the first cache.
            assert_eq!(props.remove("cacheId").as_deref(), Some("1"));
            let id = if stem == "excel-visual-analytics" {
                "5"
            } else {
                "1"
            };
            assert_eq!(twin.remove("cacheId").as_deref(), Some(id));
            // Only XLSX reports these settings.
            for (key, value) in [
                ("sort", "none"),
                ("showDataAs", "normal"),
                ("mergeLabels", "false"),
            ] {
                assert!(props.insert(key.into(), value.into()).is_none());
            }
            assert_eq!(props, twin, "{stem} {mode:?}");
        }
    }
}

#[test]
fn one_dump_warning_per_sheet_with_pivots() {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/microsoft-office/excel/excel-pivot-controls.xls");
    for mode in [SourceMode::Auto, SourceMode::Eager] {
        let options = OpenOptions::new().source_mode(mode);
        let file = litchi_ops::open_with(&path, &options).unwrap();
        let dump = file.dump().unwrap();
        let mut warnings = dump
            .warnings()
            .iter()
            .filter(|w| w.message().contains("pivot tables"));
        assert!(warnings.next().unwrap().message().contains("/sheet[2]"));
        assert!(warnings.next().is_none());
    }
}

#[test]
fn filters_match_the_linked_cache() {
    let file = litchi_ops::open(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/microsoft-office/excel/excel-pivot-controls.xls"
    ))
    .unwrap();
    let mut matches = file
        .query(r#"pivot[source="Table1"][values="Revenue:sum"][filters="Status"]"#)
        .unwrap();
    let node = matches.next().unwrap().unwrap();
    assert_eq!(
        node.positional_path().to_string(),
        "/sheet[2]/pivottable[1]"
    );
    assert!(matches.next().is_none());
    assert!(file.query("pivot[rows=Product]").unwrap().next().is_none());
}

#[test]
fn grouped_date_axis_uses_both_cache_headings_in_display_order() {
    let file = litchi_ops::open(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/libreoffice-core/sc/qa/unit/data/xls/pivottable_dates_grouping.xls"
    ))
    .unwrap();
    let mut nodes = file
        .query(r#"pivot[cols="Date2,Date"][source="Data!A1:E446"][values="Pos:count"]"#)
        .unwrap();
    let node = nodes.next().unwrap().unwrap();
    assert_eq!(
        node.positional_path().to_string(),
        "/sheet[2]/pivottable[1]"
    );
    assert!(nodes.next().is_none());
}

#[test]
fn removing_a_standalone_pivot_clears_its_result_and_only_its_cache() {
    use litchi_cfb::OleFile;
    use std::io::Cursor;

    let path = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/libreoffice-core/sc/qa/unit/data/xls/pivottable_empty_item.xls"
    );
    let source = std::fs::read(path).unwrap();
    for mode in [SourceMode::Auto, SourceMode::Eager] {
        let file = litchi_ops::open_with(path, &OpenOptions::new().source_mode(mode)).unwrap();
        assert_eq!(file.query("pivot[showLastColumn=true]").unwrap().count(), 1);
        let edit = file
            .edit(|tx| tx.remove("/sheet[1]/pivottable[1]"))
            .unwrap();
        let after = edit.file();
        assert!(after.query("pivot").unwrap().next().is_none());
        let bytes = after.to_bytes().unwrap();
        let package = litchi_xls::Package::from_bytes(&bytes).unwrap();
        let reader = package.reader_ref().unwrap();
        assert!(reader.pivot_cache_stream_ids().is_empty());
        let sheet = reader.xls_worksheet(0).unwrap();
        assert_eq!(sheet.source_pivot_table_count(), 0);
        assert_eq!(sheet.stored_cells().count(), 0);
        let mut old = OleFile::open(Cursor::new(&source), Default::default()).unwrap();
        let mut new = OleFile::open(Cursor::new(&bytes), Default::default()).unwrap();
        assert!(old.open_stream(&["_SX_DB_CUR", "0002"]).is_ok());
        assert!(new.open_stream(&["_SX_DB_CUR", "0002"]).is_err());
        for path in old.list_streams() {
            let parts: Vec<_> = path.iter().map(String::as_str).collect();
            if parts != ["Workbook"] && parts != ["_SX_DB_CUR", "0002"] {
                assert_eq!(
                    new.open_stream(&parts).unwrap(),
                    old.open_stream(&parts).unwrap()
                );
            }
        }
        assert_eq!(
            edit.patch()
                .inverse()
                .apply(after)
                .unwrap()
                .to_bytes()
                .unwrap(),
            source
        );
    }
}

#[test]
fn a_pivot_chart_keeps_its_report_and_cache() {
    let path = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/microsoft-office/excel/excel-pivot-controls.xls"
    );
    let file = litchi_ops::open(path).unwrap();
    let before = file.to_bytes().unwrap();
    assert!(file.remove("/sheet[2]/pivottable[1]").is_err());
    assert_eq!(file.to_bytes().unwrap(), before);
}

#[test]
fn a_failed_removal_keeps_output_cells_and_other_edits_still_apply() {
    use litchi_ops::{BatchMode, Code, ItemResult, Props, batch};
    let path = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/libreoffice-core/sc/qa/unit/data/xls/pivottable_empty_item.xls"
    );
    let file = litchi_ops::open(path)
        .unwrap()
        .set("/sheet[1]", Props::from_wire([("protect", "true")]))
        .unwrap();
    let before = file.to_bytes().unwrap();
    let result = file.remove("/sheet[1]/pivot[1]");
    assert_eq!(result.unwrap_err().code(), Code::UnsupportedCapability);
    assert_eq!(file.to_bytes().unwrap(), before);
    let actions = batch::from_bytes(
        br#"[{"command":"set","path":"/sheet[2]/J1","props":{"value":"keep"}},
             {"command":"remove","path":"/sheet[1]/pivottable[1]"}]"#,
        &batch::SourceLimits::default(),
    )
    .unwrap();
    let stopped = file.batch(&actions, BatchMode::Atomic).unwrap_err();
    assert_eq!(stopped.item(), Some(1));
    let commit = file.batch(&actions, BatchMode::BestEffort).unwrap();
    assert!(matches!(&commit.value()[0], ItemResult::Applied(result) if result.changed));
    assert!(
        matches!(&commit.value()[1], ItemResult::Failed(error) if error.item() == Some(1) && error.code() == Code::UnsupportedCapability)
    );
    assert_eq!(
        commit
            .file()
            .get("/sheet[1]/B6")
            .unwrap()
            .view()
            .text()
            .unwrap()
            .as_deref(),
        Some("617")
    );
    assert_eq!(commit.file().query("pivot").unwrap().count(), 1);
}

#[path = "xls_pivots/bounds.rs"]
mod bounds;
#[path = "xls_pivots/moves.rs"]
mod moves;
#[path = "xls_pivots/removal.rs"]
mod removal;

#[test]
fn pivot_filter_and_measure_order_uses_the_cache_of_the_external_report() {
    let file = litchi_ops::open(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/govdocs1/xls/790521.xls"
    ))
    .unwrap();
    let mut matched = file.query(r#"pivot[filters="Age,Period,Gender"][values="GW 1:sum,GW 2:sum,VETERANS:sum"][dataFieldNumberFormats="3,3,3"]"#).unwrap();
    assert_eq!(
        matched
            .next()
            .unwrap()
            .unwrap()
            .positional_path()
            .to_string(),
        "/sheet[1]/pivottable[1]"
    );
    assert!(matched.next().is_none());
}

#[path = "xls_pivots/damage.rs"]
mod damage;
