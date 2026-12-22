//! Address styles by their RTF names.

use super::{file, open_bytes, property};

#[test]
fn a_style_path_with_spaces_can_be_used_for_set() {
    let original = file();
    let path = "/styles/heading 1";
    let mut command = litchi_ops::BatchItem::new("set");
    command.path = Some(path.into());
    command.props = Some(litchi_ops::Props::from_wire([("bold", true)]));
    let edited = original.apply(command).unwrap().into_file();
    let reopened = open_bytes(edited.to_bytes().unwrap()).unwrap();
    assert_eq!(property(&reopened, path, "bold").as_deref(), Some("true"));
    assert_eq!(property(&reopened, "/styles/Normal", "bold"), None);
}
