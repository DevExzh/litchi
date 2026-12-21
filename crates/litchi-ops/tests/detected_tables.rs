//! Excel query-only table blocks through the public file API.
#![cfg(all(feature = "xls", feature = "xlsb", feature = "xlsx"))]

use litchi_core::FileFormat;
use litchi_ops::{BatchItem, Code, File, Key, OpenOptions, SourceMode, props};

fn paths(file: &File, selector: &str) -> Vec<String> {
    file.query(selector)
        .unwrap()
        .map(|n| n.unwrap().path().to_string())
        .collect()
}

fn assert_xls_table_noop(file: &File, selector: &str) {
    let before = file.to_bytes().unwrap();
    let renamed = file
        .set(selector, props! {Key::wire("name") => "X"})
        .unwrap();
    assert_eq!(renamed.to_bytes().unwrap(), before);
    assert_eq!(file.remove(selector).unwrap().to_bytes().unwrap(), before);
    let commit = file
        .edit(|edit| {
            edit.set(selector, props! {Key::wire("value") => "X"})?;
            edit.remove(selector)?;
            Ok::<_, litchi_ops::Error>(())
        })
        .unwrap();
    assert!(!commit.diagnostics().changed());
    assert!(commit.patch().is_noop());
    assert_eq!(commit.file().to_bytes().unwrap(), before);
}

fn replace(selector: &str) -> BatchItem<'_> {
    let mut item = BatchItem::new("set");
    item.path = Some(selector.into());
    item.props = Some(props! {Key::wire("find") => "a", Key::wire("replace") => "Z"});
    item
}

fn assert_find_noop(file: &File, selector: &str) {
    let before = file.to_bytes().unwrap();
    let commit = file.apply(replace(selector)).unwrap();
    assert_eq!(commit.value().matched(), Some(0));
    assert!(!commit.value().changed);
    assert_eq!(commit.file().to_bytes().unwrap(), before);
}

#[test]
fn find_over_a_chart_worksheet_with_only_an_inferred_table_is_a_noop() {
    let file = litchi_ops::open(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/libreoffice-core/chart2/qa/extras/data/xlsx/tdf143127.xlsx"
    ))
    .unwrap();
    assert_eq!(paths(&file, "/sheet[1] > table"), ["/sheet[1]/A1:B4"]);
    assert_find_noop(&file, "/sheet[1] > table");
}

#[test]
fn find_skips_inferred_blocks_in_order_workbooks() {
    let dir = tempfile::tempdir().unwrap();
    for (format, ext) in [
        (FileFormat::Xlsx, "xlsx"),
        (FileFormat::Xlsb, "xlsb"),
        (FileFormat::Xls, "xls"),
    ] {
        // Keep both blocks unstructured so even the broad selector has no
        // declared table. Both bodies contain the search text.
        let mut file = litchi_ops::create(format).unwrap();
        for (cell, text) in [
            ("A1", "City"),
            ("B1", "Pop"),
            ("A2", "Lima"),
            ("B2", "10"),
            ("A6", "Name"),
            ("B6", "Qty"),
            ("A7", "a"),
            ("B7", "1"),
        ] {
            let path = format!("/sheet[1]/{cell}");
            file = file
                .set(path.as_str(), props! {Key::wire("value") => text})
                .unwrap();
        }
        let path = dir.path().join(format!("order.{ext}"));
        std::fs::write(&path, file.to_bytes().unwrap()).unwrap();
        let file = litchi_ops::open(path).unwrap();
        assert_eq!(
            paths(&file, "/sheet[1] > table"),
            ["/sheet[1]/A1:B2", "/sheet[1]/A6:B7"]
        );
        assert_find_noop(&file, "/sheet[1] > table");
        assert_find_noop(&file, "/sheet[1]/table[columns~=City]");
        assert_find_noop(&file, "/sheet[1] > listobject");
        for selector in [
            "/sheet[1]/detectedtable[ref=A1:B2]",
            "/sheet[1]/table[stable=false]",
            "/sheet[1]/table[source=header-sniff]",
        ] {
            let error = file.apply(replace(selector)).unwrap_err();
            assert_eq!(error.code(), Code::UnsupportedCapability);
            assert!(error.message().contains("query-only"));
        }
        assert_eq!(
            file.apply(replace("/sheet[1]/A1:B2"))
                .unwrap()
                .value()
                .matched(),
            Some(1)
        );
    }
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
            ("F2", " a,b "),
            ("G2", "A \"quoted\" name"),
            ("H2", "Code"),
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
            let blocks = ["/sheet[1]/B2:C4", "/sheet[1]/E2:H3"];
            assert_eq!(paths(&file, "table"), blocks);
            assert_eq!(paths(&file, "/sheet[1]/detectedtable"), blocks);
            if format == FileFormat::Xls {
                assert_xls_table_noop(&file, "/sheet[1] > table");
            }
            let second = file
                .query("detectedtable[2]")
                .unwrap()
                .next()
                .unwrap()
                .unwrap();
            let columns = second
                .view()
                .format()
                .unwrap()
                .find(|p| p.key() == "columns")
                .unwrap();
            assert_eq!(
                columns.value().to_string(),
                r#"Key,"a,b","A ""quoted"" name",Code"#
            );
            assert_eq!(
                second.view().text().unwrap().as_deref(),
                Some(r#"Key,a,b,A "quoted" name,Code"#)
            );
            assert_eq!(
                paths(&file, "table[stable=false and rowCount>2]"),
                &blocks[..1]
            );
            assert!(paths(&file, "listobject").is_empty());
            assert!(!paths(&file, "*").contains(&blocks[0].to_owned()));
            assert!(paths(&file, "table[1]").is_empty());
            assert!(paths(&file, "table[last()]").is_empty());
            let node = file
                .query("detectedtable[1]")
                .unwrap()
                .next()
                .unwrap()
                .unwrap();
            assert_eq!(node.kind().as_str(), "detectedtable");
            assert_eq!(file.get(blocks[0]).unwrap().kind().as_str(), "range");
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
fn detected_table_refusals_explain_the_range_path() {
    for ext in ["xlsx", "xlsb", "xls"] {
        let file = litchi_ops::open(std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join(
            format!("../../test-data/microsoft-office/excel/excel-values-formulas-chart.{ext}"),
        ))
        .unwrap();
        let check = |error: litchi_ops::Error, expected| {
            assert_eq!(error.code(), expected, "{ext} {error}");
            assert!(error.message().contains("query-only"), "{ext} {error}");
            assert!(error.suggestion().unwrap().contains("range path"));
        };
        let set = |target: &str| {
            file.set(target, props! {Key::wire("name") => "X"})
                .unwrap_err()
        };
        for path in ["/sheet[2]/detectedtable", "/sheet[2]/detectedtable[1]"] {
            check(file.get(path).unwrap_err(), Code::UnsupportedPath);
            check(set(path), Code::UnsupportedPath);
            check(file.remove(path).unwrap_err(), Code::UnsupportedPath);
        }
        let remove_code = if ext == "xls" {
            Code::UnsupportedCapability
        } else {
            Code::UnsupportedElement
        };
        for selector in [
            "/sheet[2]/detectedtable[ref=A8:C24]",
            "/sheet[2]/table[stable=false]",
        ] {
            assert_eq!(paths(&file, selector), ["/sheet[2]/A8:C24"]);
            check(set(selector), Code::UnsupportedElement);
            check(file.remove(selector).unwrap_err(), remove_code);
        }
        let filter = "/sheet[2]/table[columns~=Scalar]";
        assert_eq!(paths(&file, filter), ["/sheet[2]/A8:C24"]);
        if ext == "xls" {
            assert_xls_table_noop(&file, filter);
        } else {
            check(set(filter), Code::ZeroMatches);
            check(file.remove(filter).unwrap_err(), Code::ZeroMatches);
        }
    }
}

#[test]
fn table_positions_count_only_declared_tables() {
    for ext in ["xlsx", "xlsb", "xls"] {
        let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join(format!(
            "../../test-data/microsoft-office/excel/excel-connections.{ext}"
        ));
        let mut file = litchi_ops::open(path).unwrap();
        for (cell, text) in [("E1", "City"), ("F1", "Pop"), ("E2", "Oslo")] {
            let path = format!("/sheet[1]/{cell}");
            file = file
                .set(path.as_str(), props! {Key::wire("value") => text})
                .unwrap();
        }
        let first = "/sheet[1]/table[1]";
        let second = "/sheet[1]/table[2]";
        assert_eq!(paths(&file, "/sheet[1]/table"), [first, "/sheet[1]/E1:F2"]);
        assert_eq!(
            paths(&file, "/sheet[1]/table[columns~=City]"),
            ["/sheet[1]/E1:F2"]
        );
        assert_find_noop(&file, "/sheet[1]/table[columns~=City]");
        assert_eq!(
            file.apply(replace("/sheet[1] > table")).unwrap_err().code(),
            Code::UnsupportedCapability
        );
        if ext == "xls" {
            assert_xls_table_noop(&file, "/sheet[1]/table[columns~=City]");
        }
        for selector in [first, "/sheet[1]/table[last()]"] {
            let declared = file.get(selector).unwrap();
            assert_eq!(declared.kind().as_str(), "table");
            assert_eq!(paths(&file, selector), [declared.path().to_string()]);
        }
        assert_eq!(file.get(second).unwrap_err().code(), Code::PathNotFound);
        assert!(paths(&file, second).is_empty());
        assert!(paths(&file, "/sheet[1]/table[columns~=City][1]").is_empty());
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
