use super::{BatchMode, Code, XML, applied, bytes_with_xml, failed, items, main_document_xml};

#[test]
fn only_paragraph_breaks_can_be_removed_and_the_following_layout_wins() {
    let step = r#"<w:sectPr><w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/></w:sectPr>"#;
    let xml = XML.replace(
        "<w:p><w:r><w:t>FIRST",
        &format!("<w:p><w:pPr>{step}</w:pPr><w:r><w:t>FIRST"),
    );
    let file = litchi_ops::open_bytes(bytes_with_xml(&xml)).unwrap();
    let commands = items(
        r#"[
        {"command":"remove","path":"/section[1]"},
        {"command":"remove","path":"/body/section[1]"},
        {"command":"set","path":"/body/p[2]","props":{"text":"changed"}}
    ]"#,
    );
    for path in ["/body/section[1]", "/section[2]"] {
        let error = file.remove(path).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedCapability);
        assert!(error.message().contains("final section"));
        assert!(error.suggestion().is_some());
    }
    let merged = file.remove("/section[1]").unwrap();
    assert_eq!(main_document_xml(&merged), xml.replace(step, ""));
    assert_eq!(merged.query("section").unwrap().count(), 1);
    assert_eq!(
        file.batch(&commands, BatchMode::Atomic).unwrap_err().item(),
        Some(1)
    );
    let commit = file.batch(&commands, BatchMode::BestEffort).unwrap();
    assert!(applied(&commit.value()[0]).changed);
    failed(&commit.value()[1], 1, Code::UnsupportedCapability);
    assert!(applied(&commit.value()[2]).changed);
    assert!(main_document_xml(commit.file()).contains(">changed<"));
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        file.to_bytes().unwrap()
    );
}
