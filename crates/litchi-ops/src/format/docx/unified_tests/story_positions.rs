//! The path a new story paragraph gets when an equation stands before it.
use crate::{File, Key, NewNode};

fn add(file: &File, parent: &str, node: NewNode<'_>) -> (File, String) {
    let commit = file.add(parent, node).unwrap();
    let path = commit.path.to_string();
    (commit.file, path)
}

#[test]
fn a_new_header_paragraph_is_counted_without_equations() {
    check_story("/", "header");
}

#[test]
fn a_new_footer_paragraph_is_counted_without_equations() {
    check_story("/", "footer");
}

#[test]
fn new_note_paragraphs_are_counted_without_equations() {
    for kind in ["footnote", "endnote"] {
        check_story("/body/p[1]", kind);
    }
}

fn check_story(parent: &str, kind: &str) {
    let omml = r#"<m:oMathPara xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:oMath><m:r><m:t>q</m:t></m:r></m:oMath></m:oMathPara>"#;
    let file = crate::create(litchi_core::FileFormat::Docx).unwrap();
    let (file, _) = add(
        &file,
        "/body",
        NewNode::wire("paragraph").prop(Key::wire("text"), "Body"),
    );
    let (file, story) = add(
        &file,
        parent,
        NewNode::wire(kind).prop(Key::wire("text"), "One"),
    );
    let (file, _) = add(
        &file,
        &story,
        NewNode::wire("equation").prop(Key::wire("omml"), omml),
    );
    let (file, path) = add(
        &file,
        &story,
        NewNode::wire("paragraph").prop(Key::wire("text"), "Two"),
    );
    assert_eq!(path, format!("{story}/p[2]"));
    let node = file.get(path.as_str()).unwrap();
    assert_eq!(node.view().text().unwrap().as_deref(), Some("Two"));
}

/// Give each positional hyperlink path in the capabilities a live first link.
pub(super) fn with_links(file: &File) -> File {
    let (file, source) = add(file, "/body", NewNode::wire("paragraph"));
    let (mut file, _) = add(
        &file,
        &source,
        NewNode::wire("hyperlink")
            .prop(Key::wire("url"), "https://example.org")
            .prop(Key::wire("text"), "site"),
    );
    for parent in ["/header[1]", "/footer[1]", "/footnote[1]", "/endnote[1]"] {
        file = add(
            &file,
            parent,
            NewNode::copy_from(&source).at(crate::Placement::Start),
        )
        .0;
    }
    file
}
