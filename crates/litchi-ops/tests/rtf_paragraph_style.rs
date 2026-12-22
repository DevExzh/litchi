#![cfg(feature = "rtf")]

use litchi_ops::{File, Key, NewNode, PropValue, open_bytes, props};

const INPUT: &[u8] = br"{\rtf1\ansi{\stylesheet{\s0 Normal;}{\s1\qc\sb120\b\fs32 Heading;}{\s2\sbasedon1\b0\i Sub;}{\*\cs3 Char;}}\pard A\par B\par\pard C\par}";
const P: &str = "/body/p[1]";

fn get(file: &File, path: &str, key: &str) -> Option<String> {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .map(|p| p.to_string())
}
fn value(file: &File, path: &str, key: &str) -> String {
    get(file, path, key).unwrap_or_else(|| panic!("missing {key} on {path}"))
}

#[test]
fn assigns_existing_paragraph_style_and_materializes_inherited_properties() {
    let f = open_bytes(INPUT).unwrap();
    let styled = f.set(P, props! {Key::wire("style")=>"Sub"}).unwrap();
    let bytes = styled.to_bytes().unwrap();
    let text = std::str::from_utf8(&bytes).unwrap();
    assert!(text.contains(r"\s2\qc\sb120"), "{text}");
    let f = open_bytes(bytes.as_slice()).unwrap();
    for (k, v) in [
        ("style", "Sub"),
        ("align", "center"),
        ("spaceBefore", "6pt"),
    ] {
        assert_eq!(value(&f, P, k), v);
    }
    for (k, v) in [("bold", "false"), ("italic", "true"), ("size", "16pt")] {
        assert_eq!(value(&f, "/body/p[1]/r[1]", k), v);
    }
    assert_eq!(get(&f, "/body/p[2]", "style"), None);
    assert_eq!(value(&f, "/body/p[2]/r[1]", "italic"), "false");
    assert_eq!(
        bytes,
        f.set(P, props! {Key::wire("style")=>"2"})
            .unwrap()
            .to_bytes()
            .unwrap()
    );
    let cleared = f
        .set(P, props! {Key::wire("style")=>PropValue::Null})
        .unwrap();
    assert_eq!(get(&cleared, P, "style"), None);
    assert_eq!(value(&cleared, P, "align"), "center");
}

#[test]
fn explicit_overrides_win_in_both_orders() {
    let f = open_bytes(INPUT).unwrap();
    for props in [
        props! {Key::wire("style")=>"1",Key::wire("spaceBefore")=>"0pt",Key::wire("align")=>"left"},
        props! {Key::wire("align")=>"left",Key::wire("spaceBefore")=>"0pt",Key::wire("style")=>"1"},
    ] {
        let styled = f.set(P, props).unwrap();
        assert_eq!(value(&styled, P, "align"), "left");
        assert_eq!(value(&styled, P, "spaceBefore"), "0pt");
        assert_eq!(value(&styled, "/body/p[1]/r[1]", "bold"), "true");
    }
    for name in ["Char", "3", "absent"] {
        assert!(f.set(P, props! {Key::wire("style")=>name}).is_err());
    }
    assert!(
        f.set(
            P,
            props! {Key::wire("style")=>"Heading",Key::wire("style")=>"Sub"}
        )
        .is_err()
    );
    let added = f
        .add(
            "/body",
            NewNode::wire("p")
                .prop(Key::wire("style"), "Heading")
                .prop(Key::wire("text"), "New"),
        )
        .unwrap()
        .file;
    assert_eq!(value(&added, "/body/p[4]", "style"), "Heading");
    assert_eq!(value(&added, "/body/p[4]/r[1]", "bold"), "true");
}
