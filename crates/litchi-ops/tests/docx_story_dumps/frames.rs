//! Ordinary content has priority over the optional frame settings.
use super::{BatchMode, blank, modify, parts};
use litchi_ops::{Key, NewNode};

const FRAME: &str = r#"<w:framePr w:w="4320" w:h="720" w:x="120" w:y="60" w:hAnchor="margin" w:vAnchor="text" w:hSpace="180" w:vSpace="180" w:wrap="around"/>"#;

fn framed(count: usize, tables: usize, header: bool) -> litchi_ops::File {
    let mut source = blank();
    if header {
        source = source
            .add(
                "/",
                NewNode::wire("header").prop(Key::wire("text"), "H".repeat(3_000_000)),
            )
            .unwrap()
            .file;
    }
    let cell = r#"<w:tc><w:tcPr><w:shd w:val="clear" w:fill="4472C4"/></w:tcPr><w:p/></w:tc>"#;
    let row = format!("<w:tr>{}</w:tr>", cell.repeat(3));
    let grid = r#"<w:gridCol w:w="3120"/>"#.repeat(3);
    let table = format!(
        "<w:tbl><w:tblPr/><w:tblGrid>{grid}</w:tblGrid>{}</w:tbl>",
        row.repeat(3)
    );
    let paragraph = format!(
        "<w:p><w:pPr>{FRAME}</w:pPr><w:r><w:t>{}</w:t></w:r></w:p>",
        "x".repeat(50)
    );
    let body = format!(
        "<w:body>{}{}",
        paragraph.repeat(count),
        table.repeat(tables)
    );
    modify(&source, "word/document.xml", |s| {
        s.replace("<w:body>", &body)
    })
}

#[test]
fn frame_settings_cannot_displace_cell_shading() {
    let doc = framed(300, 20, false);
    let dump = doc.dump().unwrap();
    assert_eq!(
        dump.items()
            .iter()
            .filter_map(|i| i.props.as_ref())
            .filter(|p| p.get(Key::wire("shd")).is_some())
            .count(),
        180
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let copy = blank().batch(dump.items(), mode).unwrap().into_file();
        assert_eq!(copy.query("tc[fill=#4472C4]").unwrap().count(), 180);
    }
}

#[test]
fn frame_settings_cannot_displace_a_header() {
    let doc = framed(1064, 0, true);
    let dump = doc.dump().unwrap();
    assert_eq!(dump.items().last().unwrap().command, "import");
    let header = parts(&doc, "word/header");
    assert!(!header.is_empty());
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let copy = blank().batch(dump.items(), mode).unwrap().into_file();
        assert_eq!(parts(&copy, "word/header"), header);
    }
}

#[test]
fn frame_positions_survive_cell_edits_and_a_story_import() {
    let file = blank()
        .add(
            "/",
            NewNode::wire("header").prop(Key::wire("text"), "Header"),
        )
        .unwrap()
        .file;
    let source = modify(&file, "word/document.xml", |s| {
        s.replace("<w:body>",r#"<w:body><w:p/><w:tbl><w:tblGrid><w:gridCol w:w="9360"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:shd w:val="clear" w:fill="4472C4"/></w:tcPr><w:p><w:pPr><w:framePr w:w="720"/><w:keepNext/></w:pPr></w:p><w:p><w:pPr><w:framePr w:w="1440"/></w:pPr></w:p></w:tc></w:tr></w:tbl><w:p><w:pPr><w:framePr w:w="2160"/></w:pPr></w:p>"#)
    });
    let dump = source.dump().unwrap();
    assert_eq!(dump.items().last().unwrap().command, "import");
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let copy = blank().batch(dump.items(), mode).unwrap().into_file();
        for (path, w) in [
            ("/body/p[1]", None),
            ("/body/tbl[1]/tr[1]/tc[1]/p[1]", Some("720")),
            ("/body/tbl[1]/tr[1]/tc[1]/p[2]", Some("1440")),
            ("/body/p[2]", Some("2160")),
        ] {
            let width = copy
                .get(path)
                .unwrap()
                .view()
                .format()
                .unwrap()
                .find(|p| p.key() == "framePr.w")
                .map(|v| v.value().to_string());
            assert_eq!(width.as_deref(), w, "{path}");
        }
    }
}
