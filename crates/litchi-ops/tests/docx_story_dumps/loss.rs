use super::{BatchMode, blank, modify};
#[test]
fn inherited_namespaces_do_not_exhaust_the_story_budget() {
    let file = modify(&blank(), "word/document.xml", |s| {
        let mut body = String::from("<w:body>");
        for i in 0..3100 {
            body.push_str(&format!(r#"<w:p><w:bookmarkStart w:id="{i}" w:name="item{i}"/><w:bookmarkEnd w:id="{i}"/></w:p>"#));
        }
        s.replace("<w:body>", &body)
    });
    let dump = file.dump().unwrap();
    let import = dump.items().last().unwrap();
    assert_eq!(import.command, "import");
    let props = import.props.as_ref().unwrap();
    assert_eq!(props.len(), 3100);
    for (_, v) in props.iter() {
        let xml = v.as_text().unwrap();
        assert_eq!(xml.matches("xmlns:").count(), 1, "{xml}");
    }
    blank().batch(dump.items(), BatchMode::Atomic).unwrap();
}
