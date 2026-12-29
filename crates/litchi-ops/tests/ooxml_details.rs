//! XLSX table, column and picture details and DOCX document defaults.
#![cfg(all(feature = "docx", feature = "xlsx"))]

#[path = "ooxml_details/columns.rs"]
mod columns;
#[path = "ooxml_details/totals.rs"]
mod totals;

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
    let check = |f: &File| assert_eq!(prop(f, path, key).as_deref(), Some(text));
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
    let cleared = file
        .apply(set(path, &[("totalFunction", "none,none")]))
        .unwrap()
        .into_file();
    round_trip(&cleared, path, "totalFunction", "none,none");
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
            .contains("101,B2)")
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
    unchanged(
        &file,
        &set("/Sheet1/col[A]", &[("numberformat", "General")]),
    );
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

#[test]
fn only_explicit_valid_field_begin_flags_are_reported() {
    let bytes = create(FileFormat::Docx).unwrap().to_bytes().unwrap();
    let mut pkg = litchi_opc::OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
    let uri = litchi_opc::PackURI::new("/word/document.xml").unwrap();
    pkg.get_part_mut(&uri).unwrap().set_blob(br#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p>
    <w:r><w:fldChar w:fldCharType="begin" w:dirty="1"/></w:r>
    <w:r><w:instrText> PAGE </w:instrText></w:r>
    <w:r><w:fldChar w:fldCharType="end"/></w:r>
    <w:r><w:fldChar w:fldCharType="begin" w:dirty="false"/></w:r>
    <w:r><w:fldChar w:fldCharType="end"/></w:r>
    <w:r><w:fldChar w:fldCharType="begin" w:dirty="bad"/></w:r>
    <w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:body></w:document>"#.to_vec());
    let file = open_bytes(litchi_opc::PackageWriter::to_bytes(&pkg).unwrap())
        .unwrap()
        .set("/", props! {Key::wire("docDefaults.bold") => true})
        .unwrap();
    let path = |n| prop(&file, &format!("/body/p[1]/r[{n}]"), "dirty");
    assert_eq!(path(1).as_deref(), Some("true"));
    assert_eq!(path(4).as_deref(), Some("false"));
    assert_eq!(path(2), None);
    assert_eq!(path(6), None);
    assert_eq!(file.query("run[dirty=true]").unwrap().count(), 1);
    assert_eq!(
        file.query("r[dirty=true][effective.bold=true]")
            .unwrap()
            .collect::<litchi_ops::Result<Vec<_>>>()
            .unwrap()
            .len(),
        1
    );
}

#[test]
fn workbook_statistics_are_from_the_application_part() {
    let package = litchi_xlsx::Package::new().unwrap();
    let mut app = package.app_props().unwrap().unwrap_or_default();
    app.app_version = Some("16.0300".to_owned());
    app.lines = Some(0);
    app.paragraphs = Some(37);
    let mut edit = package.edit_metadata().unwrap();
    edit.set_app_props(Some(app)).unwrap();
    let bytes = edit.commit().unwrap().into_package().to_bytes().unwrap();
    for mode in [litchi_ops::SourceMode::Auto, litchi_ops::SourceMode::Eager] {
        let file = litchi_ops::open_bytes_with(
            bytes.clone(),
            &litchi_ops::OpenOptions::new().source_mode(mode),
        )
        .unwrap();
        for (key, expected) in [
            ("extended.applicationVersion", "16.0300"),
            ("extended.lines", "0"),
            ("extended.paragraphs", "37"),
        ] {
            assert_eq!(prop(&file, "/", key).as_deref(), Some(expected));
        }
    }
}

#[test]
fn totals_preserve_excel_column_revision_attributes() {
    let file = create(FileFormat::Xlsx)
        .unwrap()
        .add(
            "/Sheet1",
            NewNode::wire("table")
                .prop(Key::wire("ref"), "A1:B3")
                .prop(Key::wire("totalRow"), true)
                .prop(Key::wire("totalLabel"), "Mean,"),
        )
        .unwrap()
        .file;
    let mut opc =
        litchi_opc::OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default()).unwrap();
    let uri = litchi_opc::PackURI::new("/xl/tables/table1.xml").unwrap();
    let part = opc.get_part_mut(&uri).unwrap();
    let xml=std::str::from_utf8(part.blob()).unwrap()
        .replace("<table ",r#"<table xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:xr3="http://schemas.microsoft.com/office/spreadsheetml/2016/revision3" mc:Ignorable="xr3" "#)
        .replacen("<tableColumn ",r#"<tableColumn xr3:uid="{00000000-0010-0000-0000-000001000000}" "#,1);
    part.set_blob(xml.clone().into_bytes());
    let file = open_bytes(litchi_opc::PackageWriter::to_bytes(&opc).unwrap()).unwrap();
    let path = "/Sheet1/table[1]";
    unchanged(&file, &set(path, &[("totalLabel", "Mean,")]));
    let edited = file
        .apply(set(path, &[("totalLabel", "Net,")]))
        .unwrap()
        .into_file();
    let opc = litchi_opc::OpcPackage::from_bytes(&edited.to_bytes().unwrap(), Default::default())
        .unwrap();
    assert_eq!(
        opc.get_part(&uri).unwrap().blob(),
        xml.replace("Mean", "Net").as_bytes()
    );
}
