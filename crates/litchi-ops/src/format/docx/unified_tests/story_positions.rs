//! The path a new header paragraph gets when an equation stands before it.
use crate::{File, Key, NewNode};

fn add(file: &File, parent: &str, node: NewNode<'_>) -> (File, String) {
    let commit = file.add(parent, node).unwrap();
    let path = commit.path.to_string();
    (commit.file, path)
}

#[test]
fn a_new_header_paragraph_is_counted_without_equations() {
    let omml = r#"<m:oMathPara xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:oMath><m:r><m:t>q</m:t></m:r></m:oMath></m:oMathPara>"#;
    let file = crate::create(litchi_core::FileFormat::Docx).unwrap();
    let (file, header) = add(
        &file,
        "/",
        NewNode::wire("header").prop(Key::wire("text"), "One"),
    );
    let (file, _) = add(
        &file,
        &header,
        NewNode::wire("equation").prop(Key::wire("omml"), omml),
    );
    let (file, path) = add(
        &file,
        &header,
        NewNode::wire("paragraph").prop(Key::wire("text"), "Two"),
    );
    assert_eq!(path, format!("{header}/p[2]"));
    let node = file.get(path.as_str()).unwrap();
    assert_eq!(node.view().text().unwrap().as_deref(), Some("Two"));
}
