//! The ODF object editors validate an assignment before accepting another.
#![cfg(any(
    feature = "odb",
    feature = "odf-formula",
    feature = "odi",
    feature = "odg",
    feature = "odc"
))]
use litchi_core::FileFormat;
use litchi_ops::{Code, Key, create};

#[cfg(any(feature = "odb", feature = "odf-formula"))]
#[test]
fn other_object_adds_reject_repeated_keys() {
    for (format, kind, key, first, second, extra, value) in [
        #[cfg(feature = "odb")]
        (
            FileFormat::Odb,
            "query",
            "name",
            "A",
            "B",
            "command",
            "SELECT 1",
        ),
        #[cfg(feature = "odf-formula")]
        (FileFormat::Odf, "element", "tag", "mi", "mo", "text", "X"),
    ] {
        let file = create(format).unwrap();
        let node = litchi_ops::NewNode::wire(kind)
            .prop(Key::wire(key), first)
            .prop(Key::wire(extra), value)
            .prop(Key::wire(key), second);
        let error = file.add("/", node).unwrap_err();
        assert_eq!(error.code(), Code::InvalidArgument);
        assert_eq!(error.property_wire(), Some(key));
    }
}

#[cfg(any(feature = "odi", feature = "odg", feature = "odc"))]
#[test]
fn object_sets_reject_repeated_keys() {
    for (format, path, key) in [
        #[cfg(feature = "odi")]
        (FileFormat::Odi, "/frame[1]", "width"),
        #[cfg(feature = "odc")]
        (FileFormat::Odc, "/", "width"),
        #[cfg(feature = "odg")]
        (FileFormat::Odg, "/page[1]", "name"),
    ] {
        let mut file = create(format).unwrap();
        if path == "/page[1]" {
            file = file
                .add("/", litchi_ops::NewNode::wire("page"))
                .unwrap()
                .file;
        }
        let props = litchi_ops::Props::new()
            .with(Key::wire(key), "1cm")
            .with(Key::wire(key), "2cm");
        let error = file.set(path, props).unwrap_err();
        assert_eq!(error.code(), Code::InvalidArgument);
        assert_eq!(error.property_wire(), Some(key));
    }
}
