//! Address styles by their RTF names.

use super::{file, open_bytes, property, props};

#[test]
fn a_style_path_with_spaces_can_be_used_for_set() {
    let original = file();
    let path = "/styles/heading 1";
    let edited = original
        .set(path, props! {litchi_ops::Key::wire("bold") => true})
        .unwrap();
    let reopened = open_bytes(edited.to_bytes().unwrap()).unwrap();
    assert_eq!(property(&reopened, path, "bold").as_deref(), Some("true"));
    assert_eq!(property(&reopened, "/styles/Normal", "bold"), None);
}
