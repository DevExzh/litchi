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

/// Every cell setting keeps the whole main part twice in the history.
#[test]
fn stories_travel_with_long_text_while_the_history_has_room() {
    let cell = r#"<w:tc><w:tcPr><w:vAlign w:val="center"/></w:tcPr><w:p><w:r><w:t>cell</w:t></w:r></w:p></w:tc>"#;
    let table = |rows: usize| {
        format!(
            r#"<w:tbl><w:tblPr/><w:tblGrid>{}</w:tblGrid>{}</w:tbl>"#,
            r#"<w:gridCol w:w="2000"/>"#.repeat(4),
            format!("<w:tr>{}</w:tr>", cell.repeat(4)).repeat(rows)
        )
    };
    let text = format!("<w:p><w:r><w:t>{}</w:t></w:r></w:p>", "Z".repeat(1024));
    let mark = r#"<w:p><w:bookmarkStart w:id="1" w:name="Here"/><w:bookmarkEnd w:id="1"/></w:p>"#;
    for (rows, paragraphs, kept) in [(30, 900, true), (31, 900, false)] {
        let file = modify(&blank(), "word/document.xml", |s| {
            let body = format!("{}{}{mark}", text.repeat(paragraphs), table(rows));
            s.replace("<w:body>", &format!("<w:body>{body}"))
        });
        let dump = file.dump().unwrap();
        let last = dump.items().last().unwrap();
        assert_eq!(last.command == "import", kept, "{paragraphs} paragraphs");
        blank().batch(dump.items(), BatchMode::Atomic).unwrap();
    }
}

#[test]
fn commands_past_the_operation_limit_are_not_written_twice() {
    let file = modify(&blank(), "word/document.xml", |s| {
        let text = "<w:p><w:r><w:t>Z</w:t></w:r></w:p>".repeat(5100);
        let mark =
            r#"<w:p><w:bookmarkStart w:id="1" w:name="Here"/><w:bookmarkEnd w:id="1"/></w:p>"#;
        s.replace("<w:body>", &format!("<w:body>{text}{mark}"))
    });
    let dump = file.dump().unwrap();
    assert!(dump.items().len() > 10_000);
    assert_eq!(dump.items().last().unwrap().command, "import");
}
