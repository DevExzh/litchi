//! Excel's paired XML and binary copies should expose the same report.
#![cfg(feature = "xlsb")]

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
            let mut shared = read("xlsb");
            for (key, value) in [
                ("sort", "none"),
                ("showDataAs", "normal"),
                ("mergeLabels", "false"),
            ] {
                assert!(shared.insert(key.into(), value.into()).is_none());
            }
            assert_eq!(shared, read("xlsx"), "{stem} {mode:?}");
        }
    }
}

#[test]
fn one_dump_warning_per_sheet_with_pivots() {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/microsoft-office/excel/excel-pivot-controls.xlsb");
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
fn query_range_and_measure_in_a_cache_with_error_items() {
    let file = litchi_ops::open(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/libreoffice-core/sc/qa/unit/data/xlsb/pivottable_error_item_filter.xlsb"
    ))
    .unwrap();
    let mut matches = file
        .query(r#"pivot[source="Sheet1!A1:B5"][values="a:sum"]"#)
        .unwrap();
    let node = matches.next().unwrap().unwrap();
    assert_eq!(
        node.positional_path().to_string(),
        "/sheet[1]/pivottable[1]"
    );
    assert!(matches.next().is_none());
    assert!(file.query("pivot[rows=a]").unwrap().next().is_none());
}
