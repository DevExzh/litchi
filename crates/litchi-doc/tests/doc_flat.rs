//! Word-family files stored without a compound file.

use litchi_doc::{Error, Package, is_flat_word_file};

fn fixture(name: &str) -> Vec<u8> {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/govdocs1/doc")
        .join(name);
    std::fs::read(path).unwrap()
}

#[test]
fn a_word2_file_is_recognised_as_a_flat_word_file() {
    let bytes = fixture("883207.doc");
    assert!(is_flat_word_file(&bytes));
    assert!(is_flat_word_file(&bytes[..32]));
    assert!(!is_flat_word_file(&bytes[..31]));
    assert!(!is_flat_word_file(&fixture("387660.doc")));
}

#[test]
fn a_flat_file_opens_through_its_image() {
    let bytes = fixture("883207.doc");
    let package = Package::from_bytes(&bytes).unwrap();
    assert!(package.is_flat_file());
    assert_eq!(package.to_bytes().unwrap(), bytes);
    // The image holds the file as its `WordDocument` stream.
    let image = package.shared_source();
    assert_eq!(image.open_stream(&["WordDocument"]).unwrap(), bytes);
}

#[test]
fn a_flat_file_header_with_a_short_fib_is_corrupt() {
    let bytes = fixture("883207.doc");
    assert!(matches!(
        Package::from_bytes(&bytes[..0x100]),
        Err(Error::Corrupted(_))
    ));
}
