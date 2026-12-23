//! Worksheet setup through both XLSB owners.

use super::{prop, reopen, workbook};
use litchi_ops::{Key, NewNode, props};

#[test]
fn fitting_accepts_excel_counts_and_clear_values() {
    for counts in ["+1x+2", "01x002"] {
        let file = workbook()
            .set("/Sheet1", props! {Key::wire("fitToPage") => counts})
            .unwrap();
        assert_eq!(prop(&file, "/Sheet1", "fitToPage").unwrap(), "1x2");
        for off in ["none", "false", "0"] {
            let clear = || props! {Key::wire("fitToPage") => off};
            let changed = file.set("/Sheet1", clear()).unwrap();
            assert!(prop(&changed, "/Sheet1", "fitToPage").is_none());
            assert_eq!(
                changed.set("/Sheet1", clear()).unwrap().to_bytes().unwrap(),
                changed.to_bytes().unwrap()
            );
        }
    }
}

#[test]
fn standalone_fit_flag_defaults_to_one_page() {
    use litchi_opc::{OpcPackage, PackURI, PackageWriter, SourceLimits};
    use litchi_xlsb::raw::{Limits, Records, kind};

    let mut package =
        OpcPackage::from_vec(workbook().to_bytes().unwrap(), SourceLimits::default()).unwrap();
    let uri = PackURI::new("/xl/worksheets/sheet1.bin").unwrap();
    let mut bytes = package.get_part(&uri).unwrap().blob().to_vec();
    let mut records = Records::new(&bytes, Limits::DEFAULT);
    let props = records
        .find_map(|r| r.ok().filter(|r| r.kind() == kind::WS_PROP))
        .unwrap();
    let flags = records.offset() - props.len() + 1;
    assert!(!records.any(|r| r.unwrap().kind() == kind::PAGE_SETUP));
    bytes[flags] |= 1;
    package.get_part_mut(&uri).unwrap().set_blob(bytes);
    let original = PackageWriter::to_bytes(&package).unwrap();
    let file = litchi_ops::open_bytes(original.clone()).unwrap();
    for eager in [false, true] {
        let file = reopen(&file, eager);
        assert_eq!(prop(&file, "/Sheet1", "fitToPage").as_deref(), Some("1x1"));
        assert_eq!(
            file.set("/Sheet1", props! {Key::wire("fitToPage")=>"1x1"})
                .unwrap()
                .to_bytes()
                .unwrap(),
            original
        );
        assert_eq!(
            file.dump()
                .unwrap()
                .warnings()
                .iter()
                .filter(|w| w.message().contains("worksheet setup"))
                .count(),
            1
        );
        for fields in [
            props! {Key::wire("fitToPage")=>"1x1", Key::wire("orientation")=>"landscape"},
            props! {Key::wire("orientation")=>"landscape", Key::wire("fitToPage")=>"1x1"},
        ] {
            let changed = file.set("/Sheet1", fields).unwrap();
            assert_eq!(prop(&changed, "/Sheet1", "fitToPage").unwrap(), "1x1");
            assert_eq!(
                prop(&changed, "/Sheet1", "orientation").unwrap(),
                "landscape"
            );
        }
        let cleared = file
            .set("/Sheet1", props! {Key::wire("fitToPage")=>false})
            .unwrap();
        assert!(prop(&cleared, "/Sheet1", "fitToPage").is_none());
        assert!(cleared.dump().unwrap().warnings().is_empty());
    }
}

#[test]
fn excel_print_settings_and_manual_breaks() {
    let bytes =
        include_bytes!("../../../../test-data/microsoft-office/excel/excel-interaction-print.xlsb");
    let book = litchi_ops::open_bytes(bytes.to_vec()).unwrap();
    for eager in [false, true] {
        let file = reopen(&book, eager);
        let mut same = litchi_ops::Props::new();
        for (key, expected) in [
            ("paperSize", "1"),
            ("fitToPage", "1x1"),
            ("gridlines", "true"),
            ("headings", "true"),
            ("margin.left", "0.7"),
            ("margin.right", "0.7"),
            ("margin.top", "0.5"),
            ("margin.bottom", "0.5"),
            ("margin.header", "0.3"),
            ("margin.footer", "0.3"),
        ] {
            assert_eq!(
                prop(&file, "/sheet[1]", key).as_deref(),
                Some(expected),
                "{key}"
            );
            same.push(Key::wire(key), expected);
        }
        assert_eq!(
            file.set("/sheet[1]", same).unwrap().to_bytes().unwrap(),
            bytes
        );
    }
    let file = workbook();
    let add = |key, value| NewNode::wire("pagebreak").prop(Key::wire(key), value);
    let file = file
        .add("/Sheet1", add("row", 20))
        .unwrap()
        .file
        .add("/Sheet1", add("row", 5))
        .unwrap()
        .file
        .add("/Sheet1", add("col", 3))
        .unwrap()
        .file;
    for eager in [false, true] {
        let read = reopen(&file, eager);
        assert_eq!(prop(&read, "/Sheet1", "rowBreaks").unwrap(), "5,20");
        assert_eq!(prop(&read, "/Sheet1", "colBreaks").unwrap(), "3");
    }
    assert!(
        file.add("/Sheet1", add("row", 7).prop(Key::wire("col"), 2))
            .is_err()
    );
}

#[test]
fn page_edits_are_local_reversible_and_order_independent() {
    let file = workbook()
        .add("/", NewNode::wire("sheet").prop(Key::wire("name"), "Other"))
        .unwrap()
        .file;
    let original = file.to_bytes().unwrap();
    let assignments = [
        ("gridlines", "false"),
        ("headings", "false"),
        ("orientation", "landscape"),
        ("paperSize", "9"),
        ("fitToPage", "2x0"),
        ("margin.top", "0.375"),
        ("margin.left", "0.5"),
    ];
    for reverse in [false, true] {
        let mut fields = assignments;
        if reverse {
            fields.reverse();
        }
        let mut change = litchi_ops::Props::new();
        for (key, value) in fields {
            change.push(Key::wire(key), value);
        }
        let result = file.edit(|tx| tx.set("/Other", change.clone())).unwrap();
        let edited = result.file();
        let bytes = edited.to_bytes().unwrap();
        assert_ne!(bytes, original);
        assert_eq!(
            result
                .patch()
                .inverse()
                .apply(edited)
                .unwrap()
                .to_bytes()
                .unwrap(),
            original
        );
        for eager in [false, true] {
            let read = reopen(edited, eager);
            for (key, expected) in fields {
                assert_eq!(
                    prop(&read, "/Other", key).as_deref(),
                    Some(expected),
                    "{key}"
                );
                assert_eq!(prop(&read, "/Sheet1", key), prop(&file, "/Sheet1", key));
            }
            assert_eq!(
                read.set("/Other", change.clone())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                bytes
            );
            let off = read
                .set("/Other", props! {Key::wire("fitToPage") => "none"})
                .unwrap();
            assert!(prop(&off, "/Other", "fitToPage").is_none());
            assert_eq!(prop(&off, "/Other", "paperSize").unwrap(), "9");
        }
    }
    assert!(
        file.set(
            "/Other",
            props! {Key::wire("headings") => true, Key::wire("HEADINGS") => false}
        )
        .is_err()
    );
    for bad in [
        props! {Key::wire("margin.left") => 49.0},
        props! {Key::wire("fitToPage") => "2x32768"},
        props! {Key::wire("paperSize") => -1},
    ] {
        assert!(file.set("/Other", bad).is_err());
    }
}

#[test]
fn warning_mode_keeps_the_supported_assignment() {
    use litchi_ops::batch::{Options, Unsupported};
    for (other, value, skipped, kept, expected) in [
        ("unsupported", "x", "unsupported", "gridlines", "false"),
        ("name", "Data", "gridlines", "name", "Data"),
    ] {
        for reverse in [false, true] {
            let mut fields = props! {Key::wire("gridlines")=>false, Key::wire(other)=>value};
            if reverse {
                fields.reverse();
            }
            let mut item = litchi_ops::BatchItem::new("set");
            item.path = Some("/Sheet1".into());
            item.props = Some(litchi_ops::Props::from_props(fields).unwrap());
            let file = workbook();
            assert!(file.apply(&item).is_err());
            let result = file
                .apply_with(&item, &Options::new().unsupported(Unsupported::Warn))
                .unwrap();
            assert_eq!(result.value().warnings.len(), 1);
            assert_eq!(result.value().warnings[0].property_wire(), Some(skipped));
            assert_eq!(prop(result.file(), "/sheet[1]", kept).unwrap(), expected);
        }
    }
}

#[test]
fn selector_updates_keep_unassigned_margins_and_warn_once_per_sheet() {
    use litchi_core::selector::{Path, Query, Scope};
    let file = workbook()
        .add("/", NewNode::wire("sheet").prop(Key::wire("name"), "Other"))
        .unwrap()
        .file
        .set(
            "/Sheet1",
            props! {Key::wire("margin.left")=>0.4,Key::wire("margin.right")=>0.1},
        )
        .unwrap()
        .set(
            "/Other",
            props! {Key::wire("margin.left")=>0.8,Key::wire("margin.right")=>0.2},
        )
        .unwrap();
    let sheets = Query::parse("sheet")
        .unwrap()
        .with_scope(Scope::Path(Box::new(Path::parse("/").unwrap())));
    let result = file
        .set(
            sheets,
            props! {Key::wire("margin.left")=>0.4,Key::wire("headings")=>false},
        )
        .unwrap();
    for (sheet, right) in [("/Sheet1", "0.1"), ("/Other", "0.2")] {
        assert_eq!(prop(&result, sheet, "margin.left").unwrap(), "0.4");
        assert_eq!(prop(&result, sheet, "margin.right").unwrap(), right);
        assert_eq!(prop(&result, sheet, "headings").unwrap(), "false");
    }
    let dump = result.dump().unwrap();
    assert_eq!(
        dump.warnings()
            .iter()
            .filter(|w| w.message().contains("worksheet setup"))
            .count(),
        2
    );
}

pub(super) fn check_iso(file: &super::File) {
    for eager in [false, true] {
        let read = reopen(file, eager);
        for (key, expected) in [
            ("protection.algorithm", "SHA-512"),
            ("protection.spinCount", "100000"),
            ("protection.hash", "Kg=="),
            ("protection.salt", "Kw=="),
        ] {
            assert_eq!(prop(&read, "/Sheet1", key).as_deref(), Some(expected));
        }
        assert_eq!(prop(&read, "/Sheet1", "passwordHash"), None);
        let dump = serde_json::to_string(&read.dump().unwrap()).unwrap();
        assert!(!dump.contains("protection.hash") && !dump.contains("protection.salt"));
    }
}
