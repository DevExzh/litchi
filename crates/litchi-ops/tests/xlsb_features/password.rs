//! The worksheet protection password.

use super::{prop, props, reopen, workbook};
use litchi_ops::{Code, Key};

const SHEET: &str = "/Sheet1";

#[test]
fn a_password_protects_the_sheet_and_an_empty_one_goes() {
    let plain = workbook();
    let source = plain.to_bytes().unwrap();
    let edit = plain
        .edit(|tx| tx.set(SHEET, props! {Key::wire("password") => "password"}))
        .unwrap();
    let undone = edit.patch().inverse().apply(edit.file()).unwrap();
    assert_eq!(undone.to_bytes().unwrap(), source);
    for eager in [true, false] {
        let file = reopen(edit.file(), eager);
        assert_eq!(prop(&file, SHEET, "protect").as_deref(), Some("true"));
        assert_eq!(prop(&file, SHEET, "passwordHash").as_deref(), Some("83AF"));
        let same = file
            .set(SHEET, props! {Key::wire("Password") => "password"})
            .unwrap();
        assert_eq!(same.to_bytes().unwrap(), file.to_bytes().unwrap());
        // Protecting a protected sheet again keeps its password.
        let kept = file
            .set(SHEET, props! {Key::wire("protect") => true})
            .unwrap();
        assert_eq!(kept.to_bytes().unwrap(), file.to_bytes().unwrap());
        let open = file
            .set(SHEET, props! {Key::wire("password") => ""})
            .unwrap();
        assert_eq!(prop(&open, SHEET, "protect").as_deref(), Some("true"));
        assert_eq!(prop(&open, SHEET, "passwordHash"), None);
        let off = file
            .set(
                SHEET,
                props! {Key::wire("password") => "", Key::wire("protect") => false},
            )
            .unwrap();
        assert_eq!(prop(&off, SHEET, "protect"), None);
    }
}

#[test]
fn a_password_goes_with_other_settings_in_both_orders() {
    for both in [
        props! {Key::wire("password") => "x", Key::wire("zoom") => 80, Key::wire("name") => "Data"},
        props! {Key::wire("name") => "Data", Key::wire("zoom") => 80, Key::wire("password") => "x"},
    ] {
        let file = workbook().set(SHEET, both).unwrap();
        assert_eq!(prop(&file, "/Data", "zoom").as_deref(), Some("80"));
        assert!(prop(&file, "/Data", "passwordHash").is_some());
    }
    for refused in [
        props! {Key::wire("password") => "x", Key::wire("protect") => false},
        props! {Key::wire("password") => "x", Key::wire("PASSWORD") => "x"},
        props! {Key::wire("password") => "sixteen letters!", Key::wire("zoom") => 80},
        props! {Key::wire("password") => "p\u{e4}ss", Key::wire("zoom") => 80},
    ] {
        assert!(workbook().set(SHEET, refused).is_err());
    }
    let error = workbook()
        .set("/", props! {Key::wire("password") => "x"})
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some("password"));
}
