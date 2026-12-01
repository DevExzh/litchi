//! A picture's alternative text is its OfficeArt shape's `wzDescription`,
//! for an inline picture and for a floating one.

use std::path::Path;

use litchi_doc::Package;

#[test]
fn inline_and_floating_pictures_read_their_alternative_text() {
    let path = Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/microsoft-office/word/word-visual-objects.doc");
    let package = Package::from_bytes(&std::fs::read(path).unwrap()).unwrap();
    let document = package.document();
    let mut descriptions = Vec::new();
    for paragraph in document.paragraphs().unwrap() {
        for run in paragraph.runs().unwrap() {
            if let Some(image) = run.image() {
                descriptions.extend(document.image_description(image).unwrap());
            }
        }
    }
    assert!(
        descriptions
            .iter()
            .any(|text| text.starts_with("INLINE_ALT_007: abstract JPEG")),
        "{descriptions:?}"
    );
    assert!(
        descriptions
            .iter()
            .any(|text| text.starts_with("FLOATING_ALT_007: synthetic PNG poster")),
        "{descriptions:?}"
    );
}
