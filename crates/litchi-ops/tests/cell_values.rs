//! Numeric CLI assignments and explicit cell types across spreadsheet formats.
#![cfg(any(feature = "ods", feature = "numbers", feature = "xls"))]
use litchi_ops::Props;

#[cfg(feature = "ods")]
fn formats() -> litchi_ops::File {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/libreoffice-core/sc/qa/unit/data/ods/formats.ods");
    litchi_ops::open_bytes(std::fs::read(path).unwrap()).unwrap()
}

#[cfg(feature = "ods")]
fn cell(book: &litchi_ops::File, at: &str) -> serde_json::Value {
    serde_json::to_value(book.get(at).unwrap().view()).unwrap()
}

#[cfg(feature = "ods")]
#[test]
fn libreoffice_text_section_does_not_force_string_storage() {
    let book = formats();
    let at = "/sheet[1]/A7";
    assert!(cell(&book, at)["format"].get("numberformat").is_none());
    let args = ["value=7".to_string()];
    let changed = book.set(at, Props::from_cli(&args).unwrap()).unwrap();
    assert_eq!(cell(&changed, at)["format"]["type"], "Number");
}
