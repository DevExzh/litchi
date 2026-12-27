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

#[cfg(feature = "ods")]
#[test]
fn retyping_percentage_and_currency_uses_the_raw_number() {
    let book = formats();
    for (kind, expected) in [("number", "Number"), ("string", "String")] {
        let changed = book
            .set("/sheet[1]/A2:A3", Props::from_wire([("type", kind)]))
            .unwrap();
        for (at, text) in [("/sheet[1]/A2", "0.401"), ("/sheet[1]/A3", "12345")] {
            let view = cell(&changed, at);
            assert_eq!(view["format"]["type"], expected);
            assert_eq!(view["text"], text);
        }
    }
}

#[cfg(feature = "ods")]
#[test]
fn same_numeric_assignment_preserves_percentage_and_currency() {
    let book = formats();
    let before = book.to_bytes().unwrap();
    for (at, value) in [("/sheet[1]/A2", 0.401), ("/sheet[1]/A3", 12345.0)] {
        let args = [format!("value={value:e}")];
        for props in [
            Props::from_cli(&args).unwrap(),
            Props::from_wire([("value", value)]),
        ] {
            let edit = book.edit(|tx| tx.set(at, props)).unwrap();
            assert!(!edit.diagnostics().changed());
            assert_eq!(edit.file().to_bytes().unwrap(), before);
        }
    }
}

#[cfg(feature = "numbers")]
#[test]
fn numbers_long_identifier_suggests_explicit_text() {
    let file = litchi_ops::create(litchi_core::FileFormat::Numbers).unwrap();
    let args = ["value=12345678901234567890".to_string()];
    let err = file
        .set("/sheet[1]/table[1]/A1", Props::from_cli(&args).unwrap())
        .unwrap_err();
    assert_eq!(err.code(), litchi_ops::Code::InvalidValue);
    assert!(err.suggestion().unwrap_or_default().contains("type=string"));
}

#[cfg(feature = "numbers")]
#[test]
fn numbers_honors_native_text_without_offering_a_text_format_write() {
    use litchi_numbers::{At, Package, cell::data_format::Text};
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/iwork/numbers/basic.numbers");
    let file = litchi_ops::open_bytes(std::fs::read(path).unwrap()).unwrap();
    let at = "/sheet[1]/table[1]/B2";
    let file = file.set(at, Props::from_wire([("value", "seed")])).unwrap();
    let err = file
        .set(at, Props::from_wire([("numberFormat", "@")]))
        .unwrap_err();
    assert_eq!(err.code(), litchi_ops::Code::InvalidValue);
    let body = Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
    let styled = body
        .edit_table_cell_text_format(0usize, 0usize, At::new(1, 1))
        .unwrap()
        .set(Text)
        .commit()
        .unwrap()
        .into_package();
    let mut bytes = Vec::new();
    styled.write_to(&mut bytes).unwrap();
    let file = litchi_ops::open_bytes(bytes).unwrap();
    let args = ["value=007".to_string()];
    let after = file.set(at, Props::from_cli(&args).unwrap()).unwrap();
    let cell = serde_json::to_value(after.get(at).unwrap().view()).unwrap();
    assert_eq!(cell["format"]["value"], "007");
}

#[cfg(feature = "xls")]
#[test]
fn xls_explicit_scalars_share_one_edit_and_undo() {
    let file = litchi_ops::create(litchi_core::FileFormat::Xls).unwrap();
    let before = file.to_bytes().unwrap();
    let edit = file
        .edit(|tx| {
            for (address, props) in [
                ("/Sheet1/A1", [("type", "number"), ("value", "3")]),
                ("/Sheet1/A2", [("value", "007"), ("type", "string")]),
                ("/Sheet1/A3", [("type", "boolean"), ("value", "1")]),
            ] {
                tx.set(address, Props::from_wire(props))?;
            }
            Ok::<_, litchi_ops::Error>(())
        })
        .unwrap();
    assert_eq!(edit.diagnostics().commits(), 1);
    let undo = edit.patch().inverse().apply(edit.file()).unwrap();
    assert_eq!(undo.to_bytes().unwrap(), before);
}
