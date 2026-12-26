//! The full registry includes OLE writes. A build with only native
//! PowerPoint math advertises the two OLE keys as read-only.
pub(super) fn native_only(expected: &mut serde_json::Value) {
    let equation = expected["elements"]
        .as_array_mut()
        .unwrap()
        .iter_mut()
        .find(|element| element["element"] == "equation")
        .unwrap();
    let props = &mut equation["properties"];
    props["mtef"]["add"] = false.into();
    props["mtef"]["set"] = false.into();
    props["mtef"].as_object_mut().unwrap().remove("constraint");
    props["progId"]["add"] = false.into();
}
