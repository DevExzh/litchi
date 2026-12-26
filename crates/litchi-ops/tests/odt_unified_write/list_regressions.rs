use super::{File, FileFormat};
use litchi_ops::{Code, Key, NewNode, Props};

const FIRST: &str = "/numbering/abstractNum[1]/level[1]";
fn blank() -> File {
    litchi_ops::create(FileFormat::Odt).unwrap()
}

#[test]
fn labels_reject_illegal_xml_before_publication() {
    for (fmt, key, value) in [
        ("decimal", "TeXt", "\u{1}%1"),
        ("decimal", "LeVeL0.TeXt", "%1\u{ffff}"),
        ("bullet", "text", "\0"),
        ("bullet", "text", "\u{8}"),
        ("none", "text", "\u{b}"),
    ] {
        let src = blank();
        let before = src.to_bytes().unwrap();
        let error = src
            .add(
                "/numbering",
                NewNode::wire("abstractNum")
                    .prop(Key::wire("format"), fmt)
                    .prop(Key::wire(key), value),
            )
            .unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue);
        assert_eq!(error.property_wire(), Some(key));
        assert_eq!(src.to_bytes().unwrap(), before);
    }
    let error = blank()
        .set(FIRST, Props::from_wire([("LvLTeXt", "%1\u{1}")]))
        .unwrap_err();
    assert_eq!(error.code(), Code::InvalidValue);
    assert_eq!(error.property_wire(), Some("LvLTeXt"));
}
