//! XLSX worksheet creation, including duplicate names and initial settings.

use super::*;
use litchi_ops::{
    BatchItem, BatchMode, Key, Props,
    batch::{Options, Unsupported},
};

fn sheet<'a>(props: Props<'a>) -> BatchItem<'a> {
    let mut item = BatchItem::new("add");
    item.parent = Some("/".into());
    item.kind = Some("sheet".into());
    item.props = Some(props);
    item
}

#[test]
fn insert_with_settings_and_skip_by_catalog_name() {
    let blank = create(FileFormat::Xlsx).unwrap();
    for file in [
        blank.clone(),
        litchi_ops::open("../../test-data/ooxml/xlsx/sample.xlsx").unwrap(),
    ] {
        let bytes = file.to_bytes().unwrap();
        let props = Props::from_wire([
            ("name", "Résumé"),
            ("ifExists", "skip"),
            ("position", "0"),
            ("visibility", "veryHidden"),
            ("hidden", "true"),
            ("tabColor", "#123456"),
            ("zoomScale", "125"),
            ("freeze", "B2"),
            ("gridlines", "false"),
            ("orientation", "landscape"),
            ("printArea", "A1:D7"),
            ("printTitleRows", "1:2"),
            ("margin.left", "0.4in"),
        ]);
        let first = file.apply(sheet(props.clone())).unwrap();
        assert!(first.value().changed);
        let added = first.file();
        assert_eq!(
            added.query("sheet[visibility=veryHidden]").unwrap().count(),
            1
        );
        assert_eq!(added.query("sheet[zoom=125]").unwrap().count(), 1);
        let after = added.to_bytes().unwrap();
        assert_eq!(
            member(&after, "xl/worksheets/sheet1.xml"),
            member(&bytes, "xl/worksheets/sheet1.xml")
        );
        let skipped = sheet(Props::from_wire([
            ("name", "RÉSUMÉ"),
            ("position", "1"),
            ("ifExists", "SKIP"),
            ("hidden", "false"),
            ("tabColor", "red"),
        ]));
        let repeat = added.apply(&skipped).unwrap();
        assert!(!repeat.value().changed);
        assert_eq!(repeat.value().path, first.value().path);
        assert_eq!(repeat.file().to_bytes().unwrap(), after);
        let dump = added.dump().unwrap();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let batch = file
                .batch(&[sheet(props.clone()), skipped.clone()], mode)
                .unwrap();
            assert_eq!(batch.file().to_bytes().unwrap(), after);
            assert_eq!(
                batch
                    .patch()
                    .inverse()
                    .apply(batch.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                bytes
            );
            let replay = blank.batch(dump.items(), mode).unwrap();
            assert_eq!(
                replay
                    .file()
                    .query("sheet[visibility=veryHidden]")
                    .unwrap()
                    .count(),
                1
            );
            assert_eq!(replay.file().query("sheet[zoom=125]").unwrap().count(), 1);
        }
    }
}

#[test]
fn unchanged_settings_still_create_a_sheet_and_warnings_keep_the_rest() {
    let file = create(FileFormat::Xlsx).unwrap();
    let options = Options::new().unsupported(Unsupported::Warn);
    for mut pairs in [
        [("gridlines", "true"), ("CopyFrom", "Sheet1")],
        [("zoom", "100"), ("CopyFrom", "Sheet1")],
    ] {
        for _ in 0..2 {
            let out = file
                .apply_with(sheet(Props::from_wire(pairs)), &options)
                .unwrap();
            assert!(out.value().changed);
            assert_eq!(out.value().warnings[0].property_wire(), Some("CopyFrom"));
            assert!(out.file().get("/Sheet2").is_ok());
            assert_eq!(
                out.patch()
                    .inverse()
                    .apply(out.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                file.to_bytes().unwrap()
            );
            pairs.reverse();
        }
    }
}

#[test]
fn invalid_and_conflicting_options_cannot_be_skipped() {
    let file = create(FileFormat::Xlsx).unwrap();
    for mut pairs in [
        [("visibility", "visible"), ("hidden", "true")],
        [("position", "0"), ("POSITION", "1")],
        [("ifExists", "error"), ("IFEXISTS", "skip")],
        [("zoom", "120"), ("zoomScale", "120")],
    ] {
        for _ in 0..2 {
            let err = file.apply(sheet(Props::from_wire(pairs))).unwrap_err();
            assert_eq!(err.code(), Code::InvalidArgument);
            pairs.reverse();
        }
    }
    for (key, value) in [
        ("PoSition", "-1"),
        ("poSition", "2"),
        ("IfExists", "maybe"),
        ("ZOOM", "0"),
    ] {
        let item = sheet(Props::from_wire([("name", "Other"), (key, value)]));
        let err = file
            .apply_with(item, &Options::new().unsupported(Unsupported::Warn))
            .unwrap_err();
        assert_eq!(err.code(), Code::InvalidValue);
        assert_eq!(err.property_wire(), Some(key));
    }
    let mut conflict = sheet(Props::new().with(Key::wire("position"), 0));
    conflict.index = Some(0);
    assert_eq!(
        file.apply(conflict).unwrap_err().code(),
        Code::InvalidArgument
    );
    let bad = sheet(Props::from_wire([
        ("name", "sheet1"),
        ("ifExists", "skip"),
        ("zoom", "0"),
    ]));
    assert_eq!(file.apply(bad).unwrap_err().code(), Code::InvalidValue);
}

#[test]
fn blocked_print_settings_name_the_key_and_keep_the_new_tab_in_warning_mode() {
    let options = Options::new().unsupported(Unsupported::Warn);
    for (file, name, key, value) in [
        (
            create(FileFormat::Xlsx).unwrap(),
            "A_x0041_",
            "PrintTitleRows",
            "1:2",
        ),
        (
            litchi_ops::open(
                "../../test-data/libreoffice-core/sc/qa/unit/data/xlsx/queryTableExport.xlsx",
            )
            .unwrap(),
            "Sales",
            "PrIntArea",
            "A1:B5",
        ),
    ] {
        let item = sheet(Props::from_wire([
            ("name", name),
            (key, value),
            ("zoom", "125"),
        ]));
        let error = file.apply(&item).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert_eq!(error.property_wire(), Some(key));
        let out = file.apply_with(item, &options).unwrap();
        assert_eq!(out.value().warnings[0].property_wire(), Some(key));
        assert!(out.value().changed);
        assert_eq!(out.file().query("sheet[zoom=125]").unwrap().count(), 1);
        assert_eq!(
            out.patch()
                .inverse()
                .apply(out.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            file.to_bytes().unwrap()
        );
    }
}

#[test]
fn skipping_a_duplicate_still_checks_placement() {
    let file = create(FileFormat::Xlsx).unwrap();
    let mut add = sheet(Props::from_wire([("name", "sheet1"), ("ifExists", "skip")]));
    add.index = Some(2);
    assert_eq!(file.apply(&add).unwrap_err().code(), Code::OutOfRange);
    add.index = None;
    add.after = Some("/missing".into());
    assert_eq!(file.apply(&add).unwrap_err().code(), Code::PathNotFound);
    let error = sheet(Props::from_wire([
        ("name", "sheet1"),
        ("ifExists", "error"),
    ]));
    assert_eq!(file.apply(error).unwrap_err().code(), Code::DuplicateName);
}
