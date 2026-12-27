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
