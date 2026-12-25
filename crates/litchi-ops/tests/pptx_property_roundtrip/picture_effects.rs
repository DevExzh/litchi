//! Shadow and glow of pictures.
use super::picture_fill::{FIRST, set};
use super::three_d::content;
use super::*;
use litchi_ops::PropValue::Null;

#[test]
fn a_picture_has_a_shadow_and_a_glow() {
    for file in owners(&fixture(SHAPES)) {
        for (key, text) in [("shadow", "#000000-4-45-3-40"), ("glow", "#FF0000BF-8-75")] {
            let one = set(&file, PICTURE, &[(key, text)]).unwrap();
            assert_eq!(value(&one, PICTURE, key).as_deref(), Some(text));
            assert_reapply(&one.to_bytes().unwrap(), PICTURE, key);
            for gone in [Null, "none".into()] {
                let back = one.set(PICTURE, props! { Key::wire(key) => gone }).unwrap();
                assert_eq!(content(&back), content(&file));
            }
            // The other properties of the picture stay independent.
            let two = set(&one, PICTURE, &[("opacity", "0.5"), ("src", FIRST)]).unwrap();
            assert_eq!(value(&two, PICTURE, key).as_deref(), Some(text));
        }
        let both = set(
            &file,
            PICTURE,
            &[("shadow", "#000000-4-45-3-40"), ("glow", "#FF0000BF-8-75")],
        )
        .unwrap();
        let xml = slide_xml(&both);
        assert!(xml.find("<a:glow").unwrap() < xml.find("<a:outerShdw").unwrap());
        let error = set(&file, PICTURE, &[("shadow", "striped")]).unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue);
    }
}

#[test]
fn a_new_picture_takes_the_effects() {
    let file = open_bytes(fixture(SHAPES)).unwrap();
    let node = NewNode::wire("picture")
        .prop(Key::wire("src"), FIRST)
        .prop(Key::wire("shadow"), "#000000-4-45-3-40")
        .prop(Key::wire("glow"), "#FF0000BF-8-75");
    let added = file.add("/slide[1]", node).unwrap();
    let path = added.path.to_string();
    assert_eq!(
        value(&added.file, &path, "shadow").as_deref(),
        Some("#000000-4-45-3-40")
    );
    assert_eq!(
        value(&added.file, &path, "glow").as_deref(),
        Some("#FF0000BF-8-75")
    );
}
