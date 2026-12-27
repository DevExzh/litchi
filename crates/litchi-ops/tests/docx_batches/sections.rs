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

#[test]
fn removing_the_first_break_keeps_word_headers_and_page_fields() {
    let original =
        include_bytes!("../../../../test-data/microsoft-office/word/word-tables-layout.docx");
    let file = litchi_ops::open_bytes(original.to_vec()).unwrap();
    let removed = file.remove("/section[1]").unwrap();
    let xml = main_document_xml(&removed);
    for id in ["rId6", "rId7", "rId8"] {
        assert!(xml.contains(&format!(r#"r:id="{id}""#)), "{id}");
    }
    assert!(xml.contains(r#"w:orient="landscape""#));
    assert!(xml.contains(r#"<w:cols w:num="2""#));
}

#[test]
fn removals_carry_only_missing_stories_across_each_gap() {
    use litchi_docx::section::Inventory;
    let references = |id, kinds: &[&str]| {
        let mut refs = String::new();
        for role in ["header", "footer"] {
            for kind in kinds {
                refs += &format!(r#"<w:{role}Reference w:type="{kind}" r:id="{role}{id}{kind}"/>"#);
            }
        }
        refs
    };
    let section = |i, refs: String| {
        format!(
            r#"<w:sectPr>{refs}<w:pgNumType w:start="{i}0"/><w:cols w:num="{i}"/><w:titlePg/></w:sectPr>"#
        )
    };
    let mut body = String::new();
    for (i, refs) in [
        references(1, &["default", "first", "even"]),
        references(2, &["first", "default"]),
        references(3, &["even"]),
        String::new(),
    ]
    .into_iter()
    .enumerate()
    {
        let props = section(i + 1, refs);
        body += &format!("<w:p><w:pPr>{props}</w:pPr><w:r><w:t>para{i}</w:t></w:r></w:p>");
    }
    let last = section(5, references(5, &["default"]));
    let src = format!(
        r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>{body}<w:p/>{last}</w:body></w:document>"#
    );
    let file = litchi_ops::open_bytes(bytes_with_xml(&src)).unwrap();
    let effective = |xml: &str| {
        let mut links = std::collections::BTreeMap::new();
        Inventory::parse(xml.as_bytes(), &Default::default())
            .unwrap()
            .sections()
            .iter()
            .map(|s| {
                for (role, refs) in [("header", s.headers()), ("footer", s.footers())] {
                    for r in refs {
                        links.insert((role, r.kind.to_xml()), r.relationship_id.clone());
                    }
                }
                links.clone()
            })
            .collect::<Vec<_>>()
    };
    let old = effective(&src);
    for (path, removed) in [
        ("/section[2]", &[1][..]),
        ("/section[columns<3]", &[0, 1]),
        ("/section[columns=3]", &[2]),
    ] {
        let xml = main_document_xml(&file.remove(path).unwrap());
        let after = effective(&xml);
        for (i, refs) in old.iter().enumerate().filter(|(i, _)| !removed.contains(i)) {
            assert_eq!(
                &after[i - removed.iter().filter(|n| **n < i).count()],
                refs,
                "{path} {i}"
            );
            assert!(xml.contains(&format!(r#"<w:pgNumType w:start="{}0"/>"#, i + 1)));
        }
        assert_eq!(xml.matches("<w:titlePg/>").count(), 5 - removed.len());
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let cmd = format!(r#"[{{"command":"remove","path":"{path}"}}]"#);
            let commit = file.batch(&items(&cmd), mode).unwrap();
            assert_eq!(main_document_xml(commit.file()), xml);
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
    }
    let steps = items(
        r#"[{"command":"remove","path":"/section[2]"},{"command":"remove","path":"/section[1]"}]"#,
    );
    assert_eq!(
        effective(&main_document_xml(
            file.batch(&steps, BatchMode::Atomic).unwrap().file()
        )),
        old[2..]
    );
}

#[test]
fn an_implicit_or_empty_final_section_can_inherit_a_footer() {
    let first = r#"<w:p><w:pPr><w:sectPr><w:footerReference xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" w:type="first" r:id="footer1"/></w:sectPr></w:pPr></w:p>"#;
    for last in ["", "<w:sectPr/>"] {
        let src = XML
            .replace("<w:body>", &format!("<w:body>{first}"))
            .replace("<w:sectPr/>", last);
        let file = litchi_ops::open_bytes(bytes_with_xml(&src)).unwrap();
        let xml = main_document_xml(&file.remove("/section[1]").unwrap());
        assert_eq!(xml.matches("footerReference").count(), 1);
        assert!(xml.contains(r#"r:id="footer1""#));
    }
}
