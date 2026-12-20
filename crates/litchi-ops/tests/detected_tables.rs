//! Excel query-only table blocks through the public file API.
#![cfg(all(feature = "xls", feature = "xlsb", feature = "xlsx"))]

use litchi_core::FileFormat;
use litchi_ops::{File, Key, OpenOptions, SourceMode, props};

fn paths(file: &File, selector: &str) -> Vec<String> {
    file.query(selector)
        .unwrap()
        .map(|n| n.unwrap().path().to_string())
        .collect()
}

#[test]
fn detected_tables_are_read_only_range_nodes_in_both_owner_modes() {
    for format in [FileFormat::Xls, FileFormat::Xlsb, FileFormat::Xlsx] {
        let mut file = litchi_ops::create(format).unwrap();
        for (address, text) in [
            ("B2", "Name"),
            ("C2", "Units"),
            ("B3", "Ada"),
            ("C4", "20"),
            ("E2", "Key"),
            ("F2", "Code"),
            ("F3", "A"),
            ("B6", "Reject"),
            ("C6", "123"),
            ("B7", "data"),
            ("B9", "No"),
            ("C9", "Body"),
        ] {
            let path = format!("/sheet[1]/{address}");
            file = file
                .set(path.as_str(), props! {Key::wire("value") => text})
                .unwrap();
        }
        let bytes = file.to_bytes().unwrap();
        let temp = tempfile::NamedTempFile::new().unwrap();
        std::fs::write(temp.path(), &bytes).unwrap();
        for file in [
            litchi_ops::open(temp.path()).unwrap(),
            litchi_ops::open_bytes_with(
                bytes.clone(),
                &OpenOptions::new().source_mode(SourceMode::Eager),
            )
            .unwrap(),
        ] {
            let blocks = ["/sheet[1]/B2:C4", "/sheet[1]/E2:F3"];
            assert_eq!(paths(&file, "table"), blocks);
            assert_eq!(paths(&file, "/sheet[1]/detectedtable"), blocks);
            assert_eq!(
                paths(&file, "table[stable=false and rowCount>2]"),
                &blocks[..1]
            );
            assert!(paths(&file, "listobject").is_empty());
            assert!(!paths(&file, "*").contains(&blocks[0].to_owned()));
            let node = file.query("table[1]").unwrap().next().unwrap().unwrap();
            assert_eq!(node.kind().as_str(), "detectedtable");
            assert_eq!(file.get(blocks[0]).unwrap().kind().as_str(), "range");
            assert!(file.get("/sheet[1]/detectedtable[1]").is_err());
            let props: serde_json::Value = node
                .view()
                .format()
                .unwrap()
                .map(|p| {
                    (
                        p.key().to_string(),
                        serde_json::to_value(p.value()).unwrap(),
                    )
                })
                .collect();
            assert_eq!(
                props,
                serde_json::json!({
                    "source":"header-sniff","stable":false,"ref":"B2:C4",
                    "columns":"Name,Units","dataRange":"B3:C4","rowCount":3,"columnCount":2,
                })
            );
            assert_eq!(file.to_bytes().unwrap(), bytes);
        }
    }
}

#[test]
fn declared_tables_are_not_detected_twice() {
    let file = litchi_ops::open(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/microsoft-office/excel/excel-values-formulas-chart.xlsx"
    ))
    .unwrap();
    let declared = paths(&file, "listobject");
    assert!(!declared.is_empty());
    assert!(paths(&file, "table").starts_with(&declared[..1]));
    assert!(
        !paths(&file, "detectedtable")
            .iter()
            .any(|p| p.ends_with("/A1:E5"))
    );
}
