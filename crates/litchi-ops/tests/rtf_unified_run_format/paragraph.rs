use super::{property, query};
use litchi_ops::{BatchMode, Key, NewNode, open_bytes, props};

#[test]
fn clearing_a_hanging_indent_preserves_positive_first_lines() {
    let input = br"{\rtf1\ansi\pard\fi300 A\par\pard\fi-240 B\par}";
    let file = open_bytes(input).unwrap();
    let clear = props! {Key::wire("hangingIndent")=>"0pt"};
    let first = "/body/p[1]";
    let same = file
        .batch([super::item(first, clear.clone())], BatchMode::Atomic)
        .unwrap();
    assert!(!same.diagnostics().changed());
    assert_eq!(same.file().to_bytes().unwrap(), input);
    let changed = file.set(query("p"), clear).unwrap();
    assert_eq!(property(&changed, first, "firstLineIndent"), "15pt");
    assert_eq!(property(&changed, "/body/p[2]", "firstLineIndent"), "0pt");
}

#[test]
fn document_widow_control_is_inherited_and_can_be_overridden() {
    let raw = br"{\rtf1\ansi\widowctrl\pard A\par\pard\nowidctlpar B\par\pard C\par}";
    let file = open_bytes(raw).unwrap();
    let path = "/body/p[1]";
    assert_eq!(property(&file, path, "widowControl"), "true");
    assert_eq!(property(&file, "/body/p[2]", "widowControl"), "false");
    let clear = props! {Key::wire("widowControl")=>false};
    let result = file.set(path, clear.clone()).unwrap();
    let bytes = result.to_bytes().unwrap();
    assert!(String::from_utf8_lossy(&bytes).contains(r"\pard\nowidctlpar A"));
    assert_eq!(property(&result, path, "widowControl"), "false");
    assert_eq!(property(&result, "/body/p[3]", "widowControl"), "true");
    assert_eq!(result.set(path, clear).unwrap().to_bytes().unwrap(), bytes);
    let added = file
        .add(
            "/body",
            NewNode::wire("p")
                .prop(Key::wire("text"), "D")
                .prop(Key::wire("widowControl"), false),
        )
        .unwrap();
    assert_eq!(property(&added.file, "/body/p[4]", "widowControl"), "false");
}

#[test]
fn a_named_style_stays_on_the_edited_paragraph() {
    let input = br"{\rtf1\ansi{\stylesheet{\s1 Styled;}}\s1 Text}".as_slice();
    let file = open_bytes(input).unwrap();
    let changed = file
        .set(
            "/body/p[1]/r[1]",
            props! {Key::wire("bold")=>true},
        )
        .unwrap();
    assert_eq!(property(&changed, "/body/p[1]/r[1]", "bold"), "true");
    assert_eq!(property(&changed, "/body/p[1]", "style"), "Styled");
    assert_eq!(file.to_bytes().unwrap(), input);
}
