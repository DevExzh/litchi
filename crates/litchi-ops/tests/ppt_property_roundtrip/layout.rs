//! An explicit Blank replaces a conflicting PowerPoint layout binding.
use super::{File, TEXT, VISUAL, wire_entries};
use litchi_ppt::{Package, RecordType};

pub(super) fn check_override(
    name: &str,
    path: &str,
    key: &str,
    value: &str,
    before: &[u8],
    edited: &File,
) -> bool {
    if !matches!(key, "layout" | "layoutType") || !value.eq_ignore_ascii_case("blank") {
        return false;
    }
    // PowerPoint reports Title Slide, Title and Content, or Title Only
    // on these slides. The legacy SlideAtom on each says Blank.
    let layouts: &[u16] = match name {
        VISUAL => &[1, 2, 2, 2, 6],
        TEXT => &[1, 2, 2],
        "poi/test-data/slideshow/54880_chinese.ppt" => &[1],
        "poi/test-data/slideshow/testPPT_oleWorkbook.ppt" => &[1, 2],
        _ => return false,
    };
    let at = edited
        .get(path)
        .unwrap()
        .as_ppt()
        .unwrap()
        .slide()
        .unwrap()
        .get();
    let deck = Package::from_bytes(before).unwrap().presentation().unwrap();
    let original = deck.slide_at(at).unwrap().unwrap();
    let mut expected = original.record().children.clone();
    let i = expected
        .iter()
        .position(|r| r.record_type == RecordType::RoundTripContentMasterId12Atom)
        .unwrap();
    let binding = expected.remove(i);
    assert_eq!(binding.data[4..6], layouts[at].to_le_bytes());
    let bytes = edited.to_bytes().unwrap();
    let after = Package::from_bytes(&bytes).unwrap().presentation().unwrap();
    assert_eq!(
        after.slide_at(at).unwrap().unwrap().record().children,
        expected
    );
    let repeated = edited
        .set(path, wire_entries([format!("{key}={value}").as_str()]))
        .unwrap();
    assert!(repeated.to_bytes().unwrap() == bytes);
    true
}
