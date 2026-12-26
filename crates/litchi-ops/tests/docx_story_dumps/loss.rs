use super::{BatchMode, blank, modify, sample};
#[test]
fn skipped_items_name_count_and_first_location() {
    for (file, name, count, path) in [
        (
            "poi/test-data/document/61745.docx",
            "charts",
            2,
            "/body/p[1]",
        ),
        (
            "libreoffice-core/sw/qa/extras/ooxmlexport/data/tdf103389.docx",
            "canvases",
            2,
            "/body/p[",
        ),
        (
            "libreoffice-core/sw/qa/extras/ooxmlexport/data/tdf89731.docx",
            "continuation",
            1,
            "/footnotes",
        ),
    ] {
        let dump = sample(file).dump().unwrap();
        let warnings: Vec<_> = dump
            .warnings()
            .iter()
            .map(|w| w.message())
            .filter(|m| m.contains(name))
            .collect();
        assert_eq!(warnings.len(), 1, "{file}");
        assert!(
            warnings[0].contains(path) && warnings[0].contains(&format!(" {count} ")),
            "{warnings:?}"
        );
    }
}

#[test]
fn damaged_comment_references_have_a_single_count() {
    let file = modify(&blank(), "word/document.xml", |s| {
        s.replace(
            "<w:body>",
            &format!(
                "<w:body>{}",
                r#"<w:p><w:r><w:commentReference w:id="2"/></w:r></w:p>"#.repeat(3)
            ),
        )
    });
    let dump = file.dump().unwrap();
    let warnings: Vec<_> = dump
        .warnings()
        .iter()
        .map(|w| w.message())
        .filter(|m| m.contains("comments"))
        .collect();
    assert_eq!(warnings.len(), 1);
    assert!(
        warnings[0].contains(" 3 ") && warnings[0].contains("/body/p[1]"),
        "{warnings:?}"
    );
}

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
