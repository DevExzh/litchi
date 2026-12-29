use super::*;
const PATH: &str = "/Sheet1/chart[1]";

#[test]
fn missing_points_explain_the_value_position() {
    let blank = create(FileFormat::Xlsx).unwrap();
    let node = NewNode::wire("chart").prop(Key::wire("data"), "Sales:4,8,5,3");
    let key = "Point5.Color";
    let file = blank.add("/Sheet1", node.clone()).unwrap().file;
    for error in [
        blank
            .add("/Sheet1", node.prop(Key::wire(key), "FF0000"))
            .unwrap_err(),
        file.apply(set(PATH, &[(key, "FF0000")])).unwrap_err(),
    ] {
        assert_eq!(
            (error.code(), error.property_wire()),
            (Code::UnsupportedProperty, Some(key))
        );
        assert!(
            error.message().contains("no value at this position"),
            "{error}"
        );
    }
}
