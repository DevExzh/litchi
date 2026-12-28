//! Unknown add properties are reported in the order supplied to the adapter.
#![cfg(any(feature = "odg", feature = "odc"))]

use litchi_core::FileFormat;
use litchi_ops::{Code, File, Key, NewNode, create};

fn check(file: &File, path: &str, node: NewNode<'_>) {
    for (first, second) in [("zzz", "aaa"), ("aaa", "zzz")] {
        for _ in 0..24 {
            let request = node
                .clone()
                .prop(Key::wire(first), "a")
                .prop(Key::wire(second), "b");
            let error = file.add(path, request).expect_err("unknown properties");
            assert_eq!(error.code(), Code::UnsupportedProperty);
            assert_eq!(error.property_wire(), Some(first));
        }
    }
}

#[cfg(feature = "odg")]
#[test]
fn drawing_add_names_the_first_unknown_key() {
    let file = create(FileFormat::Odg).unwrap();
    let page = NewNode::wire("page").prop(Key::wire("name"), "One");
    check(&file, "/", page.clone());
    let file = file.add("/", page).unwrap().file;
    let shape = ["x", "y", "width", "height"]
        .into_iter()
        .fold(NewNode::wire("shape"), |node, key| {
            node.prop(Key::wire(key), "1cm")
        });
    check(&file, "/page[1]", shape);
}

#[cfg(feature = "odc")]
#[test]
fn chart_add_names_the_first_unknown_key() {
    let file = create(FileFormat::Odc).unwrap();
    check(
        &file,
        "/",
        NewNode::wire("axis").prop(Key::wire("dimension"), "x"),
    );
}

#[cfg(feature = "odg")]
#[test]
fn drawing_validates_supplied_keys_before_missing_ones() {
    let file = create(FileFormat::Odg).unwrap();
    let page = NewNode::wire("page").prop(Key::wire("name"), "One");
    let err = file
        .add("/", page.clone().prop(Key::wire("name"), "Two"))
        .unwrap_err();
    assert_eq!(err.code(), Code::InvalidArgument);
    assert_eq!(err.property_wire(), Some("name"));
    let file = file.add("/", page).unwrap().file;
    for (first, second) in [("height", "width"), ("width", "height")] {
        let node = NewNode::wire("shape")
            .prop(Key::wire(first), "bad")
            .prop(Key::wire(second), "bad");
        let err = file.add("/page[1]", node).unwrap_err();
        assert_eq!(err.property_wire(), Some(first));
    }
}

#[cfg(feature = "odc")]
#[test]
fn axis_errors_follow_input_and_reject_repeats() {
    let file = create(FileFormat::Odc).unwrap();
    for (first, second, expected) in [
        ("x", "y", Code::InvalidArgument),
        ("bad", "x", Code::InvalidValue),
    ] {
        let node = NewNode::wire("axis")
            .prop(Key::wire("dimension"), first)
            .prop(Key::wire("dimension"), second);
        let err = file.add("/", node).unwrap_err();
        assert_eq!(err.code(), expected);
        assert_eq!(err.property_wire(), Some("dimension"));
    }
    for (first, second) in [("Zzz", "dimension"), ("dimension", "Zzz")] {
        let node = NewNode::wire("axis")
            .prop(Key::wire(first), "bad")
            .prop(Key::wire(second), "bad");
        assert_eq!(
            file.add("/", node).unwrap_err().property_wire(),
            Some(first)
        );
    }
}
