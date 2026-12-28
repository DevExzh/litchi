//! XLSX table, column and picture details and DOCX document defaults.
#![cfg(all(feature = "docx", feature = "xlsx"))]

use litchi_core::FileFormat;
use litchi_ops::batch::{Options, Unsupported};
use litchi_ops::{
    BatchItem, BatchMode, Code, File, Key, NewNode, Props, create, open_bytes, props,
};

fn prop(file: &File, path: &str, key: &str) -> Option<String> {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .map(|p| p.value().to_string())
}

fn set(path: &'static str, pairs: &[(&'static str, &'static str)]) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.into());
    let mut props = Props::new();
    for &(key, value) in pairs {
        props.push(Key::wire(key), value);
    }
    item.props = Some(props);
    item
}

const MODES: [BatchMode; 2] = [BatchMode::Atomic, BatchMode::BestEffort];

fn unchanged(file: &File, item: &BatchItem<'_>) {
    let bytes = file.to_bytes().unwrap();
    assert_eq!(bytes, file.apply(item).unwrap().file().to_bytes().unwrap());
}

fn round_trip(file: &File, path: &str, key: &str, text: &str) {
    let check = |f| assert_eq!(prop(f, path, key).as_deref(), Some(text));
    check(file);
    check(&open_bytes(file.to_bytes().unwrap()).unwrap());
    let dump = file.dump().unwrap();
    for mode in MODES {
        let replay = create(file.format().unwrap())
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        check(replay.file());
    }
}

#[test]
fn table_totals_update_both_parts_and_report_the_match() {
    let mut file = create(FileFormat::Xlsx).unwrap();
    for (at, v) in [
        ("A1", "Region"),
        ("B1", "Cost"),
        ("A2", "West"),
        ("B2", "17"),
    ] {
        file = file
            .set(
                format!("/Sheet1/{at}").as_str(),
                props! {Key::wire("value")=>v},
            )
            .unwrap();
    }
    let matched = |f: &File, k: &str| {
        let row = f
            .query("row[Region=West]")
            .unwrap()
            .next()
            .unwrap()
            .unwrap();
        row.view()
            .format()
            .unwrap()
            .find(|p| p.key() == k)
            .map(|p| p.value().to_string())
    };
    assert_eq!(matched(&file, "tableSource").as_deref(), Some("detected"));
    assert_eq!(matched(&file, "matchedTable").as_deref(), Some("A1:B2"));
    let file = file
        .add(
            "/Sheet1",
            NewNode::wire("table")
                .prop(Key::wire("ref"), "A1:B2")
                .prop(Key::wire("name"), "Sales")
                .prop(Key::wire("totalRow"), true)
                .prop(Key::wire("totalFunction"), "none,sum")
                .prop(Key::wire("totalLabel"), "Net,"),
        )
        .unwrap()
        .file;
    assert_eq!(matched(&file, "matchedTable").as_deref(), Some("Sales"));
    assert_eq!(matched(&file, "tableSource"), None);
    assert_eq!(prop(&file, "/Sheet1/row[2]", "matchedTable"), None);
    let path = "/Sheet1/table[1]";
    let original = set(
        path,
        &[("totalLabel", "Net,"), ("totalFunction", "none,sum")],
    );
    unchanged(&file, &original);
    let update = set(
        path,
        &[
            ("totalFunction", "none,average"),
            ("totalLabel", r"Tax\, EUR,"),
        ],
    );
    let edit = file.apply(&update).unwrap();
    round_trip(edit.file(), path, "totalLabel", r"Tax\, EUR,");
    round_trip(edit.file(), path, "totalFunction", "none,average");
    assert!(
        prop(edit.file(), "/Sheet1/B3", "formula")
            .unwrap()
            .contains("101,B2:B2")
    );
    assert_eq!(
        edit.patch()
            .inverse()
            .apply(edit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        file.to_bytes().unwrap()
    );
    unchanged(edit.file(), &update);
    for mode in MODES {
        let back = file
            .batch(&[update.clone(), original.clone()], mode)
            .unwrap();
        assert_eq!(
            prop(back.file(), path, "totalLabel").as_deref(),
            Some("Net,")
        );
        assert_eq!(
            prop(back.file(), path, "totalFunction").as_deref(),
            Some("none,sum")
        );
    }
    assert_eq!(
        file.apply(set(path, &[("totalFunction", "none,bad")]))
            .unwrap_err()
            .code(),
        Code::InvalidValue
    );
    assert_eq!(
        file.apply(set(path, &[("totalLabel", "Net,Total")]))
            .unwrap_err()
            .code(),
        Code::UnsupportedProperty
    );
}

#[test]
fn column_formats_split_bands_and_keep_explicit_cell_formats() {
    let file = create(FileFormat::Xlsx)
        .unwrap()
        .set("/Sheet1/B2", props! { Key::wire("numberformat")=>"0.0%" })
        .unwrap();
    let band = set("/Sheet1/A:C", &[("width", "14"), ("numfmt", "0.00")]);
    let file = file.apply(&band).unwrap().into_file();
    let path = "/Sheet1/col[B]";
    let change = set(path, &[("format", "date")]);
    let after = file.apply(&change).unwrap().into_file();
    for at in ["/Sheet1/col[A]", "/Sheet1/col[C]"] {
        assert_eq!(prop(&after, at, "numberformat").as_deref(), Some("0.00"));
    }
    assert_eq!(
        prop(&after, "/Sheet1/B2", "numberformat").as_deref(),
        Some("0.0%")
    );
    round_trip(&after, path, "numberformat", "yyyy-mm-dd");
    unchanged(&after, &set(path, &[("numberformat", "yyyy-mm-dd")]));
    assert_eq!(
        after
            .apply(set(path, &[("numfmt", "0"), ("format", "0")]))
            .unwrap_err()
            .code(),
        Code::InvalidArgument
    );
    for mode in MODES {
        let edit = file.batch(&[change.clone(), band.clone()], mode).unwrap();
        assert_eq!(
            prop(edit.file(), path, "numberformat").as_deref(),
            Some("0.00")
        );
    }
}

#[test]
fn unsupported_column_format_keeps_the_original_key() {
    let file = create(FileFormat::Xlsx).unwrap();
    let path = "/Sheet1/col[B]";
    let mut pairs = [("NuMfMt", "@"), ("hidden", "true")];
    for mode in MODES {
        let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
        for _ in 0..2 {
            pairs.reverse();
            let item = set(path, &pairs);
            let single = file.apply_with(&item, &options).unwrap();
            assert_eq!(single.value().warnings[0].property_wire(), Some("NuMfMt"));
            let batch = file.batch_with(&[item], &options).unwrap();
            assert_eq!(prop(batch.file(), path, "hidden").as_deref(), Some("true"));
        }
    }
}

#[test]
fn locale_is_the_default_run_language() {
    let file = create(FileFormat::Docx).unwrap();
    let a = set("/", &[("locale", "de-DE")]);
    let b = set("/", &[("locale", "fr-CA")]);
    let edit = file.apply(&a).unwrap();
    unchanged(edit.file(), &a);
    round_trip(edit.file(), "/", "locale", "de-DE");
    assert_eq!(
        edit.patch()
            .inverse()
            .apply(edit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        file.to_bytes().unwrap()
    );
    for mode in MODES {
        let back = edit.file().batch(&[b.clone(), a.clone()], mode).unwrap();
        assert_eq!(prop(back.file(), "/", "locale").as_deref(), Some("de-DE"));
    }
    assert_eq!(
        file.apply(set("/", &[("locale", "???")]))
            .unwrap_err()
            .code(),
        Code::InvalidValue
    );
}
