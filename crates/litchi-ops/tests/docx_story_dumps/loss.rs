use super::{BatchMode, NS, blank, modify, sample};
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

const CANVAS: &str = "http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas";

/// A document with `body` in front of its section.
fn with_body(body: &str) -> litchi_ops::File {
    modify(&blank(), "word/document.xml", |s| {
        s.replace("<w:body>", &format!("<w:body>{body}"))
    })
}

fn canvas(prefix: &str, uri: &str, inner: &str) -> String {
    format!(
        r#"<w:drawing><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="{uri}"><{prefix}:wpc xmlns:{prefix}="{uri}">{inner}</{prefix}:wpc></a:graphicData></a:graphic></w:drawing>"#
    )
}

/// The shape for which a block travels with the stories.
const SHAPE: &str =
    r#"<s:wsp xmlns:s="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"/>"#;
/// A link that keeps every story out.
const REFUSED: &str = r#"<w:p><w:fldSimple w:instr="HYPERLINK &quot;file:///a.docx&quot;"/></w:p>"#;

fn choice(needs: &str, chosen: &str, fallback: &str) -> String {
    format!(
        r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:wpc="{CANVAS}" xmlns:c="{CANVAS}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" Requires="{needs}">{chosen}</mc:Choice>{fallback}</mc:AlternateContent>"#
    )
}

#[test]
fn skipped_drawing_canvases_are_counted() {
    let third = |run: &str| {
        format!("<w:p/><w:p><w:r><w:t>Text</w:t></w:r></w:p><w:p><w:r>{run}</w:r></w:p>")
    };
    let skipped = ["dump skipped 1 DOCX drawing canvases starting at /body/p[3]"];
    for prefix in ["wpc", "c"] {
        let alone = canvas(prefix, CANVAS, SHAPE);
        let hidden = third(&choice(prefix, &alone, ""));
        assert_eq!(warned(&with_body(&hidden), "canvas"), skipped);
        let refused = third(&alone) + REFUSED;
        assert_eq!(warned(&with_body(&refused), "canvas"), skipped);
        // On its own a canvas travels with the stories.
        let file = with_body(&third(&alone));
        assert!(warned(&file, "canvas").is_empty());
        let replay = blank()
            .batch(file.dump().unwrap().items(), BatchMode::Atomic)
            .unwrap();
        let body = super::parts(replay.file(), "word/document.xml");
        assert!(body.iter().any(|xml| {
            memchr::memmem::find(xml, format!("<{prefix}:wpc").as_bytes()).is_some()
        }));
        // One travels, one does not: which one stays open.
        assert_eq!(
            warned(&with_body(&(third(&alone) + &hidden)), "canvas"),
            ["dump skipped 1 DOCX drawing canvases"]
        );
    }
}

#[test]
fn a_canvas_removed_with_its_chart_is_counted() {
    let chart = r#"<k:chart xmlns:k="http://schemas.openxmlformats.org/drawingml/2006/chart"/>"#;
    let mark = r#"<w:bookmarkStart w:id="1" w:name="Here"/><w:bookmarkEnd w:id="1"/>"#;
    let run = canvas("wpc", CANVAS, chart);
    let file = with_body(&format!("<w:p>{mark}<w:r>{run}</w:r></w:p>"));
    assert_eq!(
        warned(&file, "canvas"),
        ["dump skipped 1 DOCX drawing canvases starting at /body/p[1]"]
    );
    assert_eq!(
        file.dump().unwrap().items().last().unwrap().command,
        "import"
    );
}

/// Whether the dump replays in both modes with the canvases and the note.
fn canvases_travel(file: &litchi_ops::File, count: usize) {
    let dump = file.dump().unwrap();
    assert_eq!(dump.items().last().unwrap().command, "import");
    assert!(warned(file, "canvas").is_empty());
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = blank().batch(dump.items(), mode).unwrap();
        let body = super::parts(replay.file(), "word/document.xml").concat();
        assert_eq!(memchr::memmem::find_iter(&body, b":wpc>").count(), count);
        assert_eq!(super::parts(replay.file(), "word/footnotes.xml").len(), 1);
    }
}

#[test]
fn an_empty_canvas_costs_no_commands_of_its_own() {
    let empty = canvas("c", CANVAS, "").replace("></c:wpc>", "><c:bg/></c:wpc>");
    let empty = format!("<w:p><w:r><w:t>By a canvas</w:t></w:r><w:r>{empty}</w:r></w:p>");
    let note = r#"<w:p><w:r><w:footnoteReference w:id="1"/></w:r></w:p>"#;
    let with_note = |body: &str, text: &str| {
        let xml = format!(
            r#"<w:footnotes {NS}><w:footnote w:id="1"><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:footnote></w:footnotes>"#
        );
        let content =
            "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml";
        let file = with_body(&format!("{body}{note}"));
        let file = super::payloads::with_part(&file, "word/footnotes.xml", content, xml.as_bytes());
        super::payloads::related(&file, "footnotes", "footnotes.xml", false)
    };
    let text = |size: usize| format!("<w:p><w:r><w:t>{}</w:t></w:r></w:p>", "x".repeat(size));
    // Close to the limit of the history, close to that of the operations,
    // and past both when every canvas becomes a command.
    canvases_travel(
        &with_note(&(text(1024).repeat(498) + &empty), &"n".repeat(3_500_000)),
        1,
    );
    let many = with_note(&(text(1).repeat(4_999) + &empty), "Note");
    let dump = many.dump().unwrap();
    assert!(dump.items().len() <= 10_000, "{}", dump.items().len());
    blank().batch(dump.items(), BatchMode::Atomic).unwrap();
    canvases_travel(&with_note(&empty.repeat(6_000), "Note"), 6_000);
}

#[test]
fn a_canvas_that_is_not_admitted_leaves_the_others_alone() {
    let expected = ["dump skipped 1 DOCX drawing canvases starting at /body/p[1]"];
    let imports =
        |file: &litchi_ops::File| file.dump().unwrap().items().last().unwrap().command == "import";
    let vendor = canvas("wpc", CANVAS, r#"<x:data xmlns:x="urn:example:vendor"/>"#);
    let mark = r#"<w:p><w:bookmarkStart w:id="1" w:name="Here"/><w:bookmarkEnd w:id="1"/></w:p>"#;
    let file = with_body(&format!("<w:p><w:r>{vendor}</w:r></w:p>{mark}"));
    assert_eq!(warned(&file, "canvas"), expected);
    assert!(imports(&file));
    // Without compatibility markup the source keeps its spelling, and the
    // import refuses a character reference in a namespace declaration.
    let spelled = canvas("wpc", CANVAS, "").replace("Canvas\">", "Canv&#97;s\">");
    let file = modify(&blank(), "word/document.xml", |_| {
        format!(
            "<w:document {NS}><w:body><w:p><w:r>{spelled}</w:r></w:p>{mark}<w:sectPr/></w:body></w:document>"
        )
    });
    assert_eq!(warned(&file, "canvas"), expected);
    assert!(imports(&file));
}

#[test]
fn unusual_markup_does_not_hide_a_canvas() {
    let hidden = |uri: &str| {
        let run = choice("wpc", &canvas("wpc", CANVAS, SHAPE), "").replace(CANVAS, uri);
        format!("<w:p><w:r>{run}</w:r></w:p>")
    };
    // An element without a namespace, and a namespace with a reference.
    let vendor = canvas("x", "urn:example:vendor", "<vendor/>");
    let file = with_body(&format!("<w:p><w:r>{vendor}</w:r></w:p>{}", hidden(CANVAS)));
    let expected = ["dump skipped 1 DOCX drawing canvases starting at /body/p[2]"];
    assert_eq!(warned(&file, "canvas"), expected);
    let spelled = CANVAS.replace("Canvas", "Canv&#97;s");
    let file = with_body(&format!("<w:p/>{}", hidden(&spelled)));
    assert_eq!(warned(&file, "canvas"), expected);
}

#[test]
fn foreign_elements_named_like_a_canvas_change_nothing() {
    let foreign = canvas("x", "urn:example:vendor", "");
    let mark = r#"<w:p><w:bookmarkStart w:id="1" w:name="Here"/><w:bookmarkEnd w:id="1"/></w:p>"#;
    let file = with_body(&format!("<w:p><w:r>{foreign}</w:r></w:p>{mark}"));
    assert!(warned(&file, "canvas").is_empty());
    assert_eq!(
        file.dump().unwrap().items().last().unwrap().command,
        "import"
    );
    // Nor do they hide a canvas that was not chosen.
    let fallback = format!("<mc:Fallback>{foreign}</mc:Fallback>");
    let hidden = choice("wpc", &canvas("wpc", CANVAS, SHAPE), &fallback);
    let file = with_body(&format!("{mark}<w:p><w:r>{hidden}</w:r></w:p>"));
    assert_eq!(
        warned(&file, "canvas"),
        ["dump skipped 1 DOCX drawing canvases starting at /body/p[2]"]
    );
}

#[test]
fn a_canvas_behind_alternative_blocks_has_no_path() {
    let blocks = choice("w14", "<w:p/><w:p/>", "<mc:Fallback><w:p/></mc:Fallback>");
    let paragraph = format!("<w:p><w:r>{}</w:r></w:p>", canvas("wpc", CANVAS, SHAPE));
    let file = with_body(&format!("{blocks}{paragraph}"));
    assert!(warned(&file, "canvas").is_empty());
    let file = with_body(&format!("{blocks}{paragraph}{REFUSED}"));
    assert_eq!(
        warned(&file, "canvas"),
        ["dump skipped 1 DOCX drawing canvases"]
    );
}

#[test]
fn a_complex_field_counts_once() {
    for kinds in [
        ["begin", "separate", "end"],
        ["begin", "sep&#97;rate", "&#101;nd"],
        ["b&#x65;gin", "separate", "end"],
    ] {
        counts_once(kinds);
    }
}

fn counts_once([begin, separate, end]: [&str; 3]) {
    let mark = |kind| format!(r#"<w:r><w:fldChar w:fldCharType="{kind}"/></w:r>"#);
    let file = modify(&blank(), "word/document.xml", |s| {
        let page = format!(
            "{}<w:r><w:instrText> PAGE </w:instrText></w:r>{}<w:r><w:t>1</w:t></w:r>{}",
            mark(begin),
            mark(separate),
            mark(end)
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
