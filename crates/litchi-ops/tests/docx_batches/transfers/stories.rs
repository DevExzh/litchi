//! Block copies between Word stories and their local relationship sets.
use super::{BatchMode, check, content, items, open, parts};

#[test]
fn tables_and_paragraphs_can_be_copied_into_and_out_of_block_containers() {
    let file = open(false).batch(items(
        r#"[
        {"command":"add","parent":"/body","type":"table","props":{"rows":1,"cols":1,"data":"inside"}},
        {"command":"add","parent":"/body","type":"sdt","props":{"type":"richText","text":"control"}},
        {"command":"add","parent":"/","type":"header","props":{"text":"header"}},
        {"command":"add","parent":"/","type":"footer","props":{"text":"footer"}},
        {"command":"add","parent":"/body/p[2]","type":"footnote","props":{"text":"note"}},
        {"command":"add","parent":"/body/p[2]","type":"endnote","props":{"text":"end"}},
        {"command":"add","parent":"/body","type":"textbox","props":{"text":"box"}}
    ]"#), BatchMode::Atomic).unwrap().into_file();
    for dest in [
        "/body/sdt[1]",
        "/body/tbl[1]/tr[1]/tc[1]",
        "/header[1]",
        "/footer[1]",
        "/footnote[1]",
        "/endnote[1]",
        "/body/textbox[1]",
    ] {
        let copied = check(
            &file,
            &format!(
                r#"[
            {{"command":"add","parent":"{dest}","from":"/body/p[1]","before":"{dest}/p[1]"}},
            {{"command":"add","parent":"{dest}","from":"{dest}/p[1]"}},
            {{"command":"add","parent":"{dest}","from":"/body/tbl[1]"}},
            {{"command":"add","parent":"{dest}","from":"{dest}/tbl[1]"}},
            {{"command":"add","parent":"/body","from":"{dest}/tbl[2]"}},
            {{"command":"add","parent":"/body","from":"{dest}/p[3]"}}
        ]"#
            ),
        );
        assert_eq!(
            content(&copied, &format!("{dest}/p[1]")),
            "FIRST_PRIVATEtail",
            "{dest}"
        );
        assert_eq!(
            content(&copied, "/body/tbl[2]/tr[1]/tc[1]/p[1]"),
            if dest.ends_with("/tc[1]") {
                "FIRST_PRIVATEtail"
            } else {
                "inside"
            },
            "{dest}"
        );
        assert_eq!(
            content(&copied, "/body/p[4]"),
            "FIRST_PRIVATEtail",
            "{dest}"
        );
    }
}

#[test]
fn receiving_stories_resolve_their_own_picture_and_link_ids() {
    let file = litchi_ops::open_bytes(
        include_bytes!("../../../../../test-data/microsoft-office/word/word-visual-objects.docx")
            .as_slice(),
    )
    .unwrap();
    let setup = items(
        r#"[
        {"command":"add","parent":"/","type":"header","props":{"text":"title"}},
        {"command":"add","parent":"/body/p[2]","type":"footnote","props":{"text":"note"}},
        {"command":"add","parent":"/body/p[3]","type":"hyperlink","props":{"text":"site","url":"https://example.org/target"}}
    ]"#,
    );
    let file = file.batch(setup, BatchMode::Atomic).unwrap().into_file();
    let result = check(
        &file,
        r#"[
        {"command":"add","parent":"/header[1]","from":"/body/p[3]"},
        {"command":"add","parent":"/footnote[1]","from":"/header[1]/p[2]"},
        {"command":"add","parent":"/body/textbox[1]","from":"/footnote[1]/p[2]"},
        {"command":"add","parent":"/body","from":"/body/textbox[1]/p[3]"}
    ]"#,
    );
    let archive = parts(&result);
    for name in ["header1", "footnotes"] {
        let xml = std::str::from_utf8(&archive[&format!("word/{name}.xml")]).unwrap();
        let rels = std::str::from_utf8(&archive[&format!("word/_rels/{name}.xml.rels")]).unwrap();
        for (key, target) in [
            ("r:embed", "media/"),
            ("r:id", "https://example.org/target"),
        ] {
            let id = xml
                .split(&format!("{key}=\""))
                .nth(1)
                .unwrap()
                .split('"')
                .next()
                .unwrap();
            assert!(
                rels.split("/>")
                    .any(|edge| edge.contains(&format!("Id=\"{id}\"")) && edge.contains(target)),
                "{rels}"
            );
        }
    }
    let doc = std::str::from_utf8(&archive["word/document.xml"]).unwrap();
    assert_eq!(doc.matches(">site<").count(), 4);
    assert_eq!(
        archive
            .keys()
            .filter(|s| s.starts_with("word/media/"))
            .count(),
        parts(&file)
            .keys()
            .filter(|s| s.starts_with("word/media/"))
            .count()
    );
}

#[test]
fn hyperlink_addresses_belong_to_the_part_that_contains_the_paragraph() {
    let file = check(
        &open(false),
        r#"[
        {"command":"add","parent":"/body/p[2]","type":"hyperlink","props":{"text":"other","url":"https://example.org/main"}},
        {"command":"add","parent":"/body/p[1]","type":"hyperlink","props":{"text":"site","url":"https://example.org/local"}},
        {"command":"add","parent":"/","type":"header","props":{"text":"header"}},
        {"command":"add","parent":"/","type":"footer","props":{"text":"footer"}},
        {"command":"add","parent":"/body/p[2]","type":"footnote","props":{"text":"note"}},
        {"command":"add","parent":"/body/p[2]","type":"endnote","props":{"text":"end"}},
        {"command":"add","parent":"/header[1]","from":"/body/p[1]"},
        {"command":"add","parent":"/footer[1]","from":"/body/p[1]"},
        {"command":"add","parent":"/footnote[1]","from":"/body/p[1]"},
        {"command":"add","parent":"/endnote[1]","from":"/body/p[1]"}
    ]"#,
    );
    for story in ["header", "footer", "footnote", "endnote"] {
        let path = format!("/{story}[1]/p[2]/hyperlink[1]");
        assert_eq!(
            super::layout_value(&file, &path, "url").as_deref(),
            Some("https://example.org/local"),
            "{path}"
        );
    }
    assert_eq!(file.query("hyperlink[url~=local]").unwrap().count(), 5);
    assert_eq!(file.query("hyperlink[url~=main]").unwrap().count(), 1);
    assert_eq!(
        file.query("header hyperlink[url~=local]").unwrap().count(),
        1
    );
    assert_eq!(
        file.query("p:has(hyperlink[url~=local])").unwrap().count(),
        1
    );
    assert_eq!(
        file.query("header p:has(hyperlink[url~=local])")
            .unwrap()
            .count(),
        1
    );
    assert_eq!(file.query("header p").unwrap().count(), 2);
    assert_eq!(file.query("p").unwrap().count(), 2);
    assert_eq!(file.query("p:not(:empty)").unwrap().count(), 2);
}

#[test]
fn a_table_copied_to_the_end_of_a_cell_leaves_a_paragraph_last() {
    const PARAGRAPH: &str = "<w:p><w:r><w:t>last</w:t></w:r></w:p>";
    const CONTROL: &str = "<w:sdt><w:sdtContent>";
    let base = super::super::main_document_xml(&open(false));
    let cell = "/body/tbl[1]/tr[1]/tc[1]";
    for (content, parent) in [
        (
            format!("{PARAGRAPH}<w:proofErr w:type=\"spellEnd\"/>"),
            cell.to_owned(),
        ),
        (
            format!("{CONTROL}{PARAGRAPH}</w:sdtContent></w:sdt>"),
            format!("{cell}/sdt[1]"),
        ),
        (
            format!("{CONTROL}{CONTROL}{PARAGRAPH}</w:sdtContent></w:sdt></w:sdtContent></w:sdt>"),
            format!("{cell}/sdt[1]/sdt[1]"),
        ),
    ] {
        let xml = base.replace(
            "<w:sectPr/>",
            &format!("<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"2000\"/></w:tblGrid><w:tr><w:tc>{content}</w:tc></w:tr></w:tbl><w:sectPr/>"),
        );
        assert_ne!(xml, base);
        let file = litchi_ops::open_bytes(super::super::bytes_with_xml(&xml)).unwrap();
        let file = file
            .batch(
                items(r#"[{"command":"add","parent":"/body","type":"table","props":{"rows":1,"cols":1,"data":"inside"}}]"#),
                BatchMode::Atomic,
            )
            .unwrap()
            .into_file();
        let copied = check(
            &file,
            &format!(
                r#"[{{"command":"add","parent":"{parent}","from":"/body/tbl[2]","after":"{parent}/p[1]"}}]"#
            ),
        );
        assert_eq!(
            super::content(&copied, &format!("{parent}/tbl[1]/tr[1]/tc[1]/p[1]")),
            "inside"
        );
        assert_eq!(super::content(&copied, &format!("{parent}/p[2]")), "");
    }
}

#[test]
fn a_story_link_alternative_does_not_expand_other_query_kinds() {
    let file = litchi_ops::open_bytes(
        include_bytes!("../../../../../test-data/microsoft-office/word/word-visual-objects.docx")
            .as_slice(),
    )
    .unwrap();
    let file = file.batch(items(r#"[
        {"command":"add","parent":"/","type":"header","props":{"text":"top"}},
        {"command":"add","parent":"/body/p[2]","type":"footnote","props":{"text":"bottom"}},
        {"command":"add","parent":"/body/p[3]","type":"hyperlink","props":{"text":"site","url":"https://example.org/site"}},
        {"command":"add","parent":"/header[1]","from":"/body/p[3]"},
        {"command":"add","parent":"/footnote[1]","from":"/body/p[3]"}
    ]"#), BatchMode::Atomic).unwrap().into_file();
    let paths = |selector: &str| {
        file.query(selector)
            .unwrap()
            .map(|n| n.unwrap().view().path().to_string())
            .collect::<Vec<_>>()
    };
    let links = paths("hyperlink");
    assert_eq!(links.len(), 3);
    for (kind, selector) in [
        ("p", "p, hyperlink"),
        ("r", "r, hyperlink"),
        ("picture", "hyperlink, picture"),
        ("p:has(hyperlink)", "p:has(hyperlink), hyperlink"),
    ] {
        let (found, other): (Vec<_>, Vec<_>) = paths(selector)
            .into_iter()
            .partition(|p| p.contains("/hyperlink["));
        assert_eq!(other, paths(kind), "{selector}");
        assert_eq!(found, links, "{selector}");
    }
    for (kind, selector) in [("p", "footnote, p"), ("r", "footnote, r")] {
        let mut union = paths(kind);
        union.extend(paths("footnote"));
        assert_eq!(paths(selector), union);
    }
    assert_eq!(paths("footnote:has(p), r"), paths("footnote, r"));
    let mut expected = paths("p");
    expected.extend(paths("footnotes"));
    assert_eq!(paths("footnotes, p"), expected);
    expected.extend(paths("footnote"));
    assert_eq!(paths("footnotes, footnote, p"), expected);
    assert_eq!(
        paths("footnote p, r").len(),
        paths("footnote p").len() + paths("r").len()
    );
    let past_body = paths("p").len() + 1;
    assert_eq!(paths(&format!("p[{past_body}], hyperlink")), links);
    let mut expected = paths("p");
    expected.extend(paths("header p"));
    assert_eq!(paths("p, header p"), expected);
    assert_eq!(paths("p, header hyperlink").len(), paths("p").len() + 1);
}
