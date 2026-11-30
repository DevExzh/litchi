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
    match Package::from_bytes(&bytes) {
        Err(Error::UnsupportedVersion { nfib, name }) => {
            assert_eq!((nfib, name), (0x2D, "Word 2.0"));
        },
        other => panic!("expected the Word 2.0 refusal, got {other:?}"),
    }
}
