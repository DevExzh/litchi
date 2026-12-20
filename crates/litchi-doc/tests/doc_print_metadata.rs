//! Word-written printer records in both table streams.

mod common;

use litchi_cfb::{OleFile, OleFileLimits};
use litchi_core::Position;
use litchi_doc::body_text::TextTarget;
use litchi_doc::{Package, PrintDriver};
use std::io::Cursor;

const WORD_97: &[u8] = include_bytes!("../../../test-data/govdocs1/doc/522584.doc");
const WORD_2003: &[u8] = include_bytes!("../../../test-data/govdocs1/doc/500883.doc");

fn stream(bytes: &[u8], name: &str) -> Vec<u8> {
    OleFile::open(Cursor::new(bytes), OleFileLimits::default())
        .unwrap()
        .open_stream(&[name])
        .unwrap()
}

#[test]
fn word_print_records_survive_a_relocated_piece_table() {
    let source = Package::from_bytes(WORD_2003).unwrap();
    let before = source.document();
    let original = before.print_environment().unwrap().unwrap();
    assert_eq!(source.to_bytes().unwrap(), WORD_2003);

    let mut edit = source.edit().unwrap();
    edit.replace_text(
        TextTarget::body_paragraph(Position::new(0)),
        "A different length.",
    )
    .unwrap();
    let bytes = edit.commit().unwrap().into_package().to_bytes().unwrap();
    let after = Package::from_bytes(&bytes).unwrap().document();
    assert_ne!(
        before.fib().get_table_pointer(33),
        after.fib().get_table_pointer(33)
    );
    assert_eq!(after.print_environment().unwrap(), Some(original));
    for index in 27..=29 {
        assert_eq!(
            after.fib().get_table_pointer(index),
            before.fib().get_table_pointer(index)
        );
    }
}

#[test]
fn removal_scrubs_all_three_ranges_and_replays_exactly() {
    for (source, name) in [(WORD_97, "0Table"), (WORD_2003, "1Table")] {
        let package = Package::from_bytes(source).unwrap();
        let before = package.document();
        let mut expected = stream(source, name);
        let mut edit = package.edit_metadata().unwrap();
        edit.remove_print_metadata().unwrap();
        let (clean, patch) = edit.commit().unwrap().into_parts();
        let after = clean.document();
        assert!(after.print_environment().unwrap().is_none());
        for index in 27..=29 {
            let (fc, lcb) = before.fib().get_table_pointer(index).unwrap();
            assert_ne!(lcb, 0);
            expected[fc as usize..(fc + lcb) as usize].fill(0);
            assert_eq!(after.fib().get_table_pointer(index), Some((0, 0)));
        }
        assert_eq!(stream(patch.after_bytes(), name), expected);
        assert_eq!(after.text().unwrap(), before.text().unwrap());
        assert_eq!(
            clean
                .apply_metadata(&patch.inverse())
                .unwrap()
                .package()
                .to_bytes()
                .unwrap(),
            source
        );
        let mut again = clean.edit_metadata().unwrap();
        again.remove_print_metadata().unwrap();
        assert!(again.commit().unwrap().patch().is_noop());
    }
}

#[test]
fn driver_replacement_keeps_opaque_environments_and_rejects_extra_fields() {
    let package = Package::from_bytes(WORD_2003).unwrap();
    let doc = package.document();
    let original = doc.print_environment().unwrap().unwrap();
    let bytes = b"Office\xE9\0PORT:\0driver\0model\0";
    let mut edit = package.edit_metadata().unwrap();
    edit.set_print_driver(PrintDriver::parse_bytes(bytes).unwrap())
        .unwrap();
    assert!(
        edit.set_print_driver(PrintDriver::parse_bytes(b"a\0b\0c\0d\0extra").unwrap())
            .is_err()
    );
    edit.properties_mut()
        .unwrap()
        .set("title", "Updated")
        .unwrap();
    let changed = edit.commit().unwrap().into_package();
    assert_eq!(
        changed.metadata().unwrap().title.as_deref(),
        Some("Updated")
    );
    let updated = changed.document();
    let print = updated.print_environment().unwrap().unwrap();
    assert_eq!(print.driver().unwrap().bytes(), bytes);
    assert_eq!(print.portrait(), original.portrait());
    assert_eq!(print.landscape(), original.landscape());
    let mut again = changed.edit_metadata().unwrap();
    again
        .set_print_driver(print.driver().unwrap().clone())
        .unwrap();
    assert!(again.commit().unwrap().patch().is_noop());
}

#[test]
fn removal_refuses_out_of_bounds_or_aliased_data_without_changing_the_source() {
    const DRIVER: usize = 154 + 27 * 8;
    const DOP: usize = 154 + 31 * 8;
    for alias in [false, true] {
        let mut word = stream(WORD_2003, "WordDocument");
        if alias {
            word.copy_within(DOP..DOP + 8, DRIVER);
        } else {
            word[DRIVER..DRIVER + 4].fill(0xff);
        }
        let bytes = common::with_stream(WORD_2003.to_vec(), "WordDocument", word);
        let package = Package::from_bytes(&bytes).unwrap();
        let mut edit = package.edit_metadata().unwrap();
        edit.remove_print_metadata().unwrap();
        assert!(edit.commit().is_err());
        assert_eq!(package.to_bytes().unwrap(), bytes);
    }
}

#[test]
fn clearing_then_setting_authors_only_the_driver() {
    let package = Package::from_bytes(WORD_97).unwrap();
    let mut edit = package.edit_metadata().unwrap();
    edit.remove_print_metadata().unwrap();
    let driver = PrintDriver::new(b"Office", b"LPT1:", b"driver", b"model").unwrap();
    edit.set_print_driver(driver.clone()).unwrap();
    let doc = edit.commit().unwrap().into_package().document();
    let print = doc.print_environment().unwrap().unwrap();
    assert_eq!(print.driver(), Some(&driver));
    assert!(print.portrait().is_none());
    assert!(print.landscape().is_none());
}

#[test]
fn absent_print_records_ignore_offsets_even_on_protected_documents() {
    for name in [
        "ole/doc/HeaderFooterUnicode.doc",
        "microsoft-office/word/word-document-protection.doc",
        "microsoft-office/word/word-legacy-form.doc",
    ] {
        let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data")
            .join(name);
        let bytes = std::fs::read(path).unwrap();
        let package = Package::from_bytes(&bytes).unwrap();
        let doc = package.document();
        assert!(doc.print_environment().unwrap().is_none(), "{name}");
        for index in 27..=29 {
            let (fc, lcb) = doc.fib().get_table_pointer(index).unwrap();
            assert_ne!(fc, 0, "{name}");
            assert_eq!(lcb, 0, "{name}");
        }
        let mut edit = package.edit_metadata().unwrap();
        edit.remove_print_metadata().unwrap();
        let commit = edit.commit().unwrap_or_else(|err| panic!("{name} {err}"));
        assert!(!commit.diagnostics().changed(), "{name}");
        assert!(commit.patch().is_noop(), "{name}");
        assert_eq!(commit.package().to_bytes().unwrap(), bytes, "{name}");
    }
}

#[test]
fn removal_clears_only_pairs_with_nonzero_lengths() {
    let mut word = stream(WORD_2003, "WordDocument");
    let portrait = 154 + 28 * 8;
    word[portrait..portrait + 4].fill(0xff);
    word[portrait + 4..portrait + 8].fill(0);
    let source = common::with_stream(WORD_2003.to_vec(), "WordDocument", word);
    let package = Package::from_bytes(&source).unwrap();
    let mut edit = package.edit_metadata().unwrap();
    edit.remove_print_metadata().unwrap();
    let clean = edit.commit().unwrap().into_package().document();
    assert_eq!(clean.fib().get_table_pointer(27), Some((0, 0)));
    assert_eq!(clean.fib().get_table_pointer(28), Some((u32::MAX, 0)));
    assert_eq!(clean.fib().get_table_pointer(29), Some((0, 0)));
}

#[test]
fn driver_constructor_preserves_ansi_bytes_and_bounds_all_four_names() {
    use litchi_doc::Error;
    use litchi_doc::parts::print_environment::MAX_PRINT_METADATA_BYTES;

    let driver = PrintDriver::new(b"Office\xE9", b"", b"drv", b"model").unwrap();
    assert_eq!(driver.bytes(), b"Office\xE9\0\0drv\0model\0");
    assert_eq!(driver, PrintDriver::parse_bytes(driver.bytes()).unwrap());
    for index in 0..4 {
        let mut names = [b"".as_slice(); 4];
        names[index] = b"bad\0name";
        let [printer, port, driver, product] = names;
        assert!(matches!(
            PrintDriver::new(printer, port, driver, product),
            Err(Error::InvalidArgument(_))
        ));
    }
    let name = vec![b'a'; MAX_PRINT_METADATA_BYTES - 4];
    let maximum = PrintDriver::new(&name, b"", b"", b"").unwrap();
    assert_eq!(maximum.bytes().len(), MAX_PRINT_METADATA_BYTES);
    assert!(matches!(
        PrintDriver::new(&name, b"", b"", b"b"),
        Err(Error::InvalidArgument(_))
    ));
}
