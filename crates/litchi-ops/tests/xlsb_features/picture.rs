//! Picture source replacement and property admission.

use super::{NewNode, PNG, prop, props, reopen, workbook};
use litchi_ops::Key;

const GIF: &str = "data:image/gif;base64,R0lGODlhAQABAIAAAAAAAP///ywAAAAAAQABAAACAUwAOw==";
const PATH: &str = "/Sheet1/picture[1]";

fn picture() -> NewNode<'static> {
    NewNode::wire("picture")
        .prop(Key::wire("src"), PNG)
        .prop(Key::wire("alt"), "Logo")
        .prop(Key::wire("rotation"), 22)
        .prop(Key::wire("anchor"), "C4:D9")
}

#[test]
fn replace_one_embedded_image_and_retain_its_anchor() {
    let original = workbook()
        .add("/Sheet1", picture())
        .unwrap()
        .file
        .add("/Sheet1", picture())
        .unwrap()
        .file;
    for eager in [false, true] {
        let file = reopen(&original, eager);
        let before = file.to_bytes().unwrap();
        let edit = file
            .edit(|edit| {
                edit.set(PATH, props! {Key::wire("image") => GIF})?;
                Ok(())
            })
            .unwrap();
        let changed = reopen(edit.file(), eager);
        assert_eq!(
            prop(&changed, PATH, "contentType").as_deref(),
            Some("image/gif")
        );
        assert_eq!(
            prop(&changed, "/Sheet1/picture[2]", "contentType").as_deref(),
            Some("image/png")
        );
        for key in ["name", "alt", "x", "y", "width", "height", "rotation"] {
            assert_eq!(prop(&changed, PATH, key), prop(&file, PATH, key), "{key}");
        }
        let same = changed.set(PATH, props! {Key::wire("path")=>GIF}).unwrap();
        assert_eq!(same.to_bytes().unwrap(), changed.to_bytes().unwrap());
        assert_eq!(
            edit.patch()
                .inverse()
                .apply(edit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            before
        );
    }
}

#[test]
fn picture_conflicts_are_atomic_in_either_order() {
    let file = workbook().add("/Sheet1", picture()).unwrap().file;
    let before = file.to_bytes().unwrap();
    for props in [
        props! {Key::wire("image") => GIF, Key::wire("src") => PNG},
        props! {Key::wire("src") => PNG, Key::wire("path") => GIF},
        props! {Key::wire("flip") => "both", Key::wire("flipH") => false},
        props! {Key::wire("flipH") => false, Key::wire("flip") => "both"},
        props! {Key::wire("name") => "changed", Key::wire("src") => "data:,bad"},
    ] {
        assert!(file.set(PATH, props).is_err());
        assert_eq!(file.to_bytes().unwrap(), before);
    }
    for add in [
        picture().prop(Key::wire("x"), 3),
        picture()
            .prop(Key::wire("flipBoth"), true)
            .prop(Key::wire("flipV"), false),
        picture()
            .prop(Key::wire("flipV"), false)
            .prop(Key::wire("flipBoth"), true),
    ] {
        assert!(file.add("/Sheet1", add).is_err());
    }
}
