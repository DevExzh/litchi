//! Columns without a stored layout keep their width under other settings.

use super::{fixture, property};
use litchi_ops::{File, Key, open_bytes, props};

/// The width of a column in 1/256 character.
fn width(file: &File, path: &str) -> Option<f64> {
    property(file, path, "width").map(|text| text.parse::<f64>().unwrap() * 256.0)
}

/// A book with eight default characters, and one whose standard width is
/// 2,998 while `DefColWidth` holds ten characters.
fn books() -> [(File, f64); 2] {
    let standard = litchi_ops::open(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/poi/test-data/spreadsheet/SharedFormulaTest.xls"
    ))
    .unwrap();
    [(open_bytes(fixture()).unwrap(), 2340.0), (standard, 2998.0)]
}

#[test]
fn hiding_and_outlining_keep_the_default_width() {
    for (book, default) in books() {
        let changed = book
            .edit(|tx| {
                tx.set("/sheet[1]/col[H]", props! {Key::wire("hidden") => true})?;
                tx.set("/sheet[1]/col[J]", props! {Key::wire("outlineLevel") => 2})?;
                Ok(())
            })
            .unwrap();
        for path in ["/sheet[1]/col[H]", "/sheet[1]/col[J]"] {
            assert_eq!(width(changed.file(), path), Some(default), "{path}");
        }
    }
}

#[test]
fn a_number_format_keeps_the_default_width() {
    let book = open_bytes(fixture()).unwrap();
    let path = "/sheet[1]/col[H]";
    let code = props! {Key::wire("numberformat") => "0.00"};
    let changed = book.set(path, code).unwrap();
    assert_eq!(width(&changed, path), Some(2340.0));
    let narrow = props! {Key::wire("numberformat") => "0", Key::wire("width") => 4};
    let changed = book.set(path, narrow).unwrap();
    assert_eq!(width(&changed, path), Some(1024.0));
}
