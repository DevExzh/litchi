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

#[test]
fn fitted_rows_keep_their_column_widths_on_replay() {
    let source = open_bytes(fixture()).unwrap();
    let dump = source.dump().unwrap();
    assert!(dump.warnings().is_empty(), "{:?}", dump.warnings());
    for mode in [
        litchi_ops::BatchMode::Atomic,
        litchi_ops::BatchMode::BestEffort,
    ] {
        let replay = litchi_ops::create(litchi_core::FileFormat::Xls)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        assert_eq!(width(replay.file(), "/Data/col[B]"), Some(20. * 256.));
        assert_eq!(
            property(replay.file(), "/Data/col[E]", "hidden").as_deref(),
            Some("true")
        );
        assert_eq!(
            property(replay.file(), "/Data/row[1]", "customHeight"),
            None
        );
    }
}

#[test]
fn too_wide_column_keeps_the_saved_height_and_warns() {
    let mut bytes = fixture();
    let at = bytes
        .windows(10)
        .position(|p| p[..2] == [0x7d, 0] && p[4..10] == [1, 0, 1, 0, 0, 20])
        .unwrap();
    bytes[at + 8..at + 10].copy_from_slice(&65535_u16.to_le_bytes());
    let file = open_bytes(bytes).unwrap();
    let dump = file.dump().unwrap();
    let first = dump
        .items()
        .iter()
        .find(|i| i.path.as_deref() == Some("/sheet[1]/row[1]"))
        .unwrap();
    assert_eq!(
        first
            .props
            .as_ref()
            .unwrap()
            .get(Key::wire("height"))
            .unwrap()
            .as_text(),
        Some("12.75pt")
    );
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.to_string().contains("column"))
    );
}

#[test]
fn an_unavailable_default_width_keeps_the_saved_height_only_on_its_sheet() {
    let source = litchi_ops::open(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/poi/test-data/spreadsheet/1904DateWindowing.xls"
    ))
    .unwrap();
    let dump = source.dump().unwrap();
    let item = dump
        .items()
        .iter()
        .find(|i| i.path.as_deref() == Some("/sheet[1]/row[1]"))
        .unwrap();
    assert_eq!(
        item.props
            .as_ref()
            .unwrap()
            .get(Key::wire("height"))
            .unwrap()
            .as_text(),
        Some("13pt")
    );
    let columns: Vec<_> = dump
        .warnings()
        .iter()
        .map(ToString::to_string)
        .filter(|w| w.contains("column"))
        .collect();
    assert_eq!(columns.len(), 1);
    assert!(columns[0].contains("/sheet[1]"));
}
