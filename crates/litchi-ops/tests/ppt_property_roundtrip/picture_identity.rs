use super::{Code, PNG, open, props, same, set, wire_entries};

#[test]
fn picture_id_is_public_and_stable_across_renames() {
    let original = open(PNG);
    let path = "/slide[1]/picture[1]";
    let id = original
        .get(path)
        .unwrap()
        .as_ppt()
        .unwrap()
        .shape()
        .unwrap()
        .id();
    assert_eq!(props(&original, path)["id"], id.to_string());

    let renamed = set(&original, path, &["name=Logo"]);
    let fields = props(&renamed, path);
    assert_eq!(fields["id"], id.to_string());
    assert_eq!(fields["name"], "Logo");
    same(&renamed, path, &["name=Logo"]);
    let refused = renamed
        .set(path, wire_entries(&["name=Changed", "id=123"][..]))
        .unwrap_err();
    assert_eq!(refused.code(), Code::UnsupportedProperty);
    assert_eq!(props(&renamed, path), fields);
}
