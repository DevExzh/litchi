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
    for (rows, paragraphs) in [(30, 900), (31, 900)] {
        let file = modify(&blank(), "word/document.xml", |s| {
            let body = format!("{}{}{mark}", text.repeat(paragraphs), table(rows));
            s.replace("<w:body>", &format!("<w:body>{body}"))
        });
        let dump = file.dump().unwrap();
        let last = dump.items().last().unwrap();
        assert_eq!(last.command, "import", "{rows} rows");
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

fn warned(file: &litchi_ops::File, name: &str) -> Vec<String> {
    let dump = file.dump().unwrap();
    blank().batch(dump.items(), BatchMode::Atomic).unwrap();
    dump.warnings()
        .iter()
        .map(|w| w.message().to_owned())
        .filter(|m| m.contains(name))
        .collect()
}

#[test]
fn references_to_missing_notes_are_counted() {
    for kind in ["footnote", "endnote"] {
        let file = modify(&blank(), "word/document.xml", |s| {
            let text = "<w:p><w:r><w:t>Text</w:t></w:r></w:p>";
            let note = format!(r#"<w:p><w:r><w:{kind}Reference w:id="2"/></w:r></w:p>"#);
            s.replace("<w:body>", &format!("<w:body>{text}{note}{note}"))
        });
        assert_eq!(
            warned(&file, kind),
            [format!(
                "dump skipped 2 DOCX {kind}s starting at /body/p[2]"
            )]
        );
    }
}

#[test]
fn skipped_drawing_canvases_are_counted() {
    let mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    let uri = "http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas";
    let file = |prefix: &str, alternative: bool, more: &str| {
        let mut canvas =
            format!(r#"<w:drawing><{prefix}:wpc xmlns:{prefix}="{uri}"/></w:drawing>"#);
        if alternative {
            canvas = format!(
                r#"<mc:AlternateContent xmlns:mc="{mc}"><mc:Choice xmlns:{prefix}="{uri}" Requires="{prefix}">{canvas}</mc:Choice></mc:AlternateContent>"#
            );
        }
        modify(&blank(), "word/document.xml", |s| {
            s.replace(
                "<w:body>",
                &format!(
                    r#"<w:body><w:p/><w:p><w:r><w:t>Text</w:t></w:r></w:p><w:p><w:r>{canvas}</w:r></w:p>{more}"#
                ),
            )
        })
    };
    let expected = ["dump skipped 1 DOCX drawing canvases starting at /body/p[3]"];
    for prefix in ["wpc", "c"] {
        assert_eq!(warned(&file(prefix, true, ""), "canvas"), expected);
        // Such a link keeps every story out.
        let link = r#"<w:p><w:fldSimple w:instr="HYPERLINK &quot;file:///a.docx&quot;"/></w:p>"#;
        assert_eq!(warned(&file(prefix, false, link), "canvas"), expected);
        // On its own a canvas travels with the stories.
        let alone = file(prefix, false, "");
        assert!(warned(&alone, "canvas").is_empty());
        let dump = alone.dump().unwrap();
        let replay = blank().batch(dump.items(), BatchMode::Atomic).unwrap();
        let body = super::parts(replay.file(), "word/document.xml");
        assert!(body.iter().any(|xml| {
            memchr::memmem::find(xml, format!("<{prefix}:wpc").as_bytes()).is_some()
        }));
    }
}

#[test]
fn a_complex_field_counts_once() {
    let mark = |kind| format!(r#"<w:r><w:fldChar w:fldCharType="{kind}"/></w:r>"#);
    let file = modify(&blank(), "word/document.xml", |s| {
        let page = format!(
            "{}<w:r><w:instrText> PAGE </w:instrText></w:r>{}<w:r><w:t>1</w:t></w:r>{}",
            mark("begin"),
            mark("separate"),
            mark("end")
        );
        // Such a link keeps every story out.
        let link = r#"<w:fldSimple w:instr="HYPERLINK &quot;file:///a.docx&quot;"/>"#;
        s.replace(
            "<w:body>",
            &format!("<w:body><w:p>{page}</w:p><w:p>{link}</w:p>"),
        )
    });
    assert_eq!(
        warned(&file, "fields"),
        ["dump skipped 2 DOCX fields starting at /body/p[1]"]
    );
}
