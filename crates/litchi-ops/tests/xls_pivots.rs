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
