use super::{BatchMode, blank, modify};
#[test]
fn list_numbers_follow_allocated_instances_inside_blocks_and_stories() {
    let xml = r#"<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>"#;
    let body = format!(
        r#"<w:p>{xml}<w:bookmarkStart w:name="item" w:id="3"/><w:r><w:t>A</w:t></w:r><w:bookmarkEnd w:id="3"/></w:p><w:p>{xml}<w:r><w:t>B</w:t></w:r></w:p>"#
    );
    let source = blank()
        .add(
            "/",
            litchi_ops::NewNode::wire("header").prop(litchi_ops::Key::wire("text"), "Page"),
        )
        .unwrap()
        .file;
    let source = modify(&source, "word/document.xml", |s| {
        s.replace("<w:body>", &format!("<w:body>{body}"))
    });
    let source = modify(&source, "word/header1.xml", |s| {
        s.replace("<w:p>", &format!("<w:p>{xml}"))
    });
    let dest = modify(&blank(), "word/numbering.xml", |s| {
        s.replace(
            "</w:numbering>",
            r#"<w:num w:numId="100"><w:abstractNumId w:val="0"/></w:num></w:numbering>"#,
        )
    });
    let items = source.dump().unwrap();
    let copy = dest.batch(items.items(), BatchMode::Atomic).unwrap();
    for (name, n) in [("word/document.xml", 2), ("word/header", 1)] {
        let xml = String::from_utf8(super::parts(copy.file(), name).pop().unwrap()).unwrap();
        assert_eq!(xml.matches(r#"w:numId w:val="101""#).count(), n, "{name}");
    }
}
