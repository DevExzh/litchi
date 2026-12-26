//! Excel's paired XML and binary copies should expose the same report.
#![cfg(all(feature = "xlsb", feature = "xlsx"))]

use litchi_ops::{OpenOptions, SourceMode};
use std::collections::BTreeMap;

#[test]
fn excel_pivot_properties() {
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
            assert_eq!(read("xlsb"), read("xlsx"), "{stem} {mode:?}");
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
