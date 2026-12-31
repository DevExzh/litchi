//! The marks of DOCX pictures (decorative, click link, effect extent, SVG
//! with its fallback), the type of an existing break and the direction of a
//! new numbering level.
#![cfg(feature = "docx")]

use litchi_core::FileFormat;
use litchi_ops::{BatchMode, Code, File, Key, NewNode, Props};

/// A 4x2 PNG.
const PNG: &str = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAYAAAB/qH1jAAAAEklEQVR4nGP4z8DwHxkzoAsAAA8hD/EEN8afAAAAAElFTkSuQmCC";
/// `<svg xmlns="http://www.w3.org/2000/svg" width="2in" height="1in"/>`.
const SVG: &str = "data:image/svg+xml;base64,PHN2ZyB4bWxucz0iaHR0cDovL3d3dy53My5vcmcvMjAwMC9zdmciIHdpZHRoPSIyaW4iIGhlaWdodD0iMWluIi8+";
const PICTURE: &str = "/body/p[1]/picture[1]";
const DOCUMENT: &str = "word/document.xml";

fn props<'a>(inputs: &[(&'a str, &'a str)]) -> Props<'a> {
    let mut props = Props::new();
    for &(name, value) in inputs {
        props.push(Key::wire(name), value);
    }
    props
}

fn value(file: &File, path: &str, name: &str) -> Option<String> {
    let node = file.get(path).unwrap();
    let mut format = node.view().format().unwrap();
    format.find(|p| p.key() == name).map(|p| p.to_string())
}

fn try_add(
    file: &File,
    parent: &str,
    kind: &'static str,
    inputs: &[(&str, &str)],
) -> litchi_ops::Result<File> {
    let node = NewNode::wire(kind).with_props(props(inputs))?;
    Ok(file.add(parent, node)?.file)
}

fn add(file: &File, parent: &str, kind: &'static str, inputs: &[(&str, &str)]) -> File {
    try_add(file, parent, kind, inputs).unwrap()
}

fn sample() -> File {
    let file = litchi_ops::create(FileFormat::Docx).unwrap();
    add(&file, "/body", "paragraph", &[("text", "one")])
}

fn picture(inputs: &[(&str, &str)]) -> File {
    let mut all = vec![("src", PNG)];
    all.extend_from_slice(inputs);
    add(&sample(), "/body/p[1]", "picture", &all)
}

fn names(file: &File) -> Vec<String> {
    let bytes = file.to_bytes().unwrap();
    let archive = zip::ZipArchive::new(std::io::Cursor::new(bytes)).unwrap();
    archive
        .file_names()
        .map(|name| name.unwrap().into_owned())
        .collect()
}

fn part(file: &File, name: &str) -> String {
    let bytes = file.to_bytes().unwrap();
    let mut archive = zip::ZipArchive::new(std::io::Cursor::new(bytes)).unwrap();
    let mut text = String::new();
    std::io::Read::read_to_string(&mut archive.by_name(name).unwrap(), &mut text).unwrap();
    text
}

#[test]
fn a_picture_is_marked_as_decorative_and_unmarked() {
    let set =
        |file: &File, value: &str| file.set(PICTURE, props(&[("decorative", value)])).unwrap();
    for link in [&[][..], &[("link", "https://example.test/a?b=1&c=2")]] {
        let file = picture(link);
        let before = part(&file, DOCUMENT);
        assert_eq!(value(&file, PICTURE, "decorative"), None);
        assert_eq!(part(&set(&file, "false"), DOCUMENT), before);
        let marked = set(&file, "true");
        assert_eq!(
            value(&marked, PICTURE, "decorative").as_deref(),
            Some("true")
        );
        let xml = part(&marked, DOCUMENT);
        // Word's extension, after the link.
        assert!(xml.contains("{C183D7F6-B498-43B3-948B-1728B52AA6E4}"));
        assert_eq!(part(&set(&marked, "true"), DOCUMENT), xml);
        assert_eq!(part(&set(&marked, "false"), DOCUMENT), before);
        // A new picture carries the same mark.
        let mut inputs = link.to_vec();
        inputs.push(("decorative", "true"));
        assert_eq!(part(&picture(&inputs), DOCUMENT), xml);
        // Other keys of the same element, in one assignment.
        let both = file
            .set(PICTURE, props(&[("decorative", "true"), ("alt", "a")]))
            .unwrap();
        assert_eq!(value(&both, PICTURE, "alt").as_deref(), Some("a"));
        assert_eq!(value(&both, PICTURE, "decorative").as_deref(), Some("true"));
        assert_eq!(
            value(&both, PICTURE, "link").as_deref(),
            link.first().map(|l| l.1)
        );
    }
    let error = picture(&[])
        .set(PICTURE, props(&[("decorative", "maybe")]))
        .unwrap_err();
    assert_eq!(error.code(), Code::InvalidValue);
}

#[test]
fn a_new_picture_links_to_an_address_or_a_bookmark() {
    for (link, target) in [
        (
            "https://example.test/a?b=1&c=2",
            r#"Target="https://example.test/a?b=1&amp;c=2" TargetMode="External""#,
        ),
        ("#Chapter", r##"Target="#Chapter""##),
    ] {
        let file = picture(&[("link", link)]);
        assert_eq!(value(&file, PICTURE, "link").as_deref(), Some(link));
        let relationships = part(&file, "word/_rels/document.xml.rels");
        assert!(relationships.contains(target), "{relationships}");
        // Word writes the link on the drawing and on the picture.
        assert_eq!(part(&file, DOCUMENT).matches("a:hlinkClick").count(), 2);
        let reopened = litchi_ops::open_bytes(file.to_bytes().unwrap()).unwrap();
        assert_eq!(value(&reopened, PICTURE, "link").as_deref(), Some(link));
        // The link goes with its picture.
        let removed = file.remove(PICTURE).unwrap();
        let relationships = part(&removed, "word/_rels/document.xml.rels");
        assert!(!relationships.contains("hyperlink"), "{relationships}");
    }
    assert_eq!(value(&picture(&[]), PICTURE, "link"), None);
    for link in ["javascript:alert(1)", "DATA:text/html,x", "#", "a\u{1}b"] {
        let error = try_add(
            &sample(),
            "/body/p[1]",
            "picture",
            &[("src", PNG), ("link", link)],
        )
        .unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue, "{link}");
        assert_eq!(error.property(), Some(Key::wire("link")), "{link}");
    }
    let error = picture(&[])
        .set(PICTURE, props(&[("link", "https://example.test/")]))
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
}

#[test]
fn a_new_picture_reserves_space_for_effects() {
    let file = picture(&[("effectExtent", "19050, 0,-5,12700")]);
    let xml = part(&file, DOCUMENT);
    assert!(xml.contains(r#"<wp:effectExtent l="19050" t="0" r="-5" b="12700"/>"#));
    for value in ["1,2,3", "1,2,3,4,5", "a,0,0,0", "99999999999999,0,0,0"] {
        let error = try_add(
            &sample(),
            "/body/p[1]",
            "picture",
            &[("src", PNG), ("effectExtent", value)],
        )
        .unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue, "{value}");
        assert_eq!(error.property(), Some(Key::wire("effectExtent")), "{value}");
    }
}

#[test]
fn an_svg_picture_keeps_a_raster_image_beside_it() {
    let new = |inputs: &[(&str, &str)]| {
        let mut all = vec![("src", SVG)];
        all.extend_from_slice(inputs);
        add(&sample(), "/body/p[1]", "picture", &all)
    };
    for inputs in [&[][..], &[("fallback", PNG)]] {
        let file = new(inputs);
        assert_eq!(value(&file, PICTURE, "width").as_deref(), Some("5.08cm"));
        assert_eq!(value(&file, PICTURE, "height").as_deref(), Some("2.54cm"));
        let xml = part(&file, DOCUMENT);
        assert!(xml.contains("{96DAC541-7B7A-43D3-8B79-37D633B846F1}"));
        let media = |extension: &str| {
            names(&file)
                .iter()
                .filter(|name| name.starts_with("word/media/") && name.ends_with(extension))
                .count()
        };
        assert_eq!((media(".png"), media(".svg")), (1, 1));
        assert!(part(&file, "[Content_Types].xml").contains("image/svg+xml"));
        // A new raster image replaces both.
        let raster = file.set(PICTURE, props(&[("src", PNG)])).unwrap();
        assert!(!part(&raster, DOCUMENT).contains("svgBlip"));
    }
    let refused =
        |inputs: &[(&str, &str)]| try_add(&sample(), "/body/p[1]", "picture", inputs).unwrap_err();
    let error = refused(&[("src", PNG), ("fallback", PNG)]);
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert_eq!(error.property(), Some(Key::wire("fallback")));
    let error = refused(&[("src", SVG), ("fallback", SVG)]);
    assert_eq!(error.code(), Code::InvalidValue);
    assert_eq!(error.property(), Some(Key::wire("fallback")));
}

#[test]
fn a_break_changes_its_type() {
    let file = add(&sample(), "/body/p[1]", "break", &[("breakType", "line")]);
    let file = add(&file, "/body/p[1]", "break", &[("type", "page")]);
    let path = "/body/p[1]/break[1]";
    let before = part(&file, DOCUMENT);
    assert_eq!(
        value(&file, path, "breakType").as_deref(),
        Some("textWrapping")
    );
    let set = |file: &File, value: &str| file.set(path, props(&[("breakType", value)])).unwrap();
    for same in ["line", "textWrapping"] {
        assert_eq!(part(&set(&file, same), DOCUMENT), before);
    }
    for kind in ["page", "column"] {
        let changed = set(&file, kind);
        assert_eq!(value(&changed, path, "breakType").as_deref(), Some(kind));
        assert_eq!(
            value(&changed, "/body/p[1]/break[2]", "breakType").as_deref(),
            Some("page")
        );
        assert_eq!(part(&set(&changed, "line"), DOCUMENT), before);
    }
    let error = file.set(path, props(&[("breakType", "x")])).unwrap_err();
    assert_eq!(error.code(), Code::InvalidValue);
    assert!(
        try_add(
            &file,
            "/body/p[1]",
            "break",
            &[("type", "page"), ("breakType", "column")]
        )
        .is_err()
    );
}

#[test]
fn a_new_level_runs_right_to_left() {
    let file = add(
        &sample(),
        "/numbering",
        "abstractNum",
        &[("format", "decimal")],
    );
    let levels = "/numbering/abstractNum[1]";
    let new = |key: &str, direction: &str| {
        let input = [("ilvl", "7"), ("indent", "720"), (key, direction)];
        part(&add(&file, levels, "level", &input), "word/numbering.xml")
    };
    for key in ["direction", "dir", "bidi"] {
        for on in ["rtl", "true", "1", "right-to-left", "RightToLeft"] {
            assert!(new(key, on).contains("<w:bidi/>"), "{key} {on}");
        }
        for off in ["ltr", "false", "0", "left-to-right", "lefttoright"] {
            assert!(!new(key, off).contains("w:bidi"), "{key} {off}");
        }
    }
    let props = Props::new()
        .with(Key::wire("ilvl"), 7)
        .with(Key::wire("bidi"), true);
    let node = NewNode::wire("level").with_props(props).unwrap();
    let typed = file.add(levels, node).unwrap().file;
    assert!(part(&typed, "word/numbering.xml").contains("<w:bidi/>"));
    for (first, second) in [("true", "ltr"), ("0", "rtl")] {
        let both = [("ilvl", "7"), ("bidi", first), ("direction", second)];
        let error = try_add(&file, levels, "level", &both).unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue);
    }
    for wrong in ["2", "yes", "up"] {
        let error = try_add(&file, levels, "level", &[("ilvl", "7"), ("bidi", wrong)]);
        assert_eq!(error.unwrap_err().code(), Code::InvalidValue, "{wrong}");
    }
    let both = [("ilvl", "7"), ("dir", "rtl"), ("direction", "ltr")];
    let error = try_add(&file, levels, "level", &both).unwrap_err();
    assert_eq!(error.code(), Code::InvalidValue);
    assert_eq!(error.property_wire(), Some("direction"));
}

#[test]
fn a_dump_keeps_the_types_of_breaks() {
    let mut file = sample();
    for kind in ["line", "page", "column"] {
        file = add(&file, "/body/p[1]", "break", &[("breakType", kind)]);
    }
    let dump = file.dump().unwrap();
    assert!(dump.warnings().is_empty());
    let blank = litchi_ops::create(FileFormat::Docx).unwrap();
    let replayed = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
    for (index, kind) in ["textWrapping", "page", "column"].into_iter().enumerate() {
        let path = format!("/body/p[1]/break[{}]", index + 1);
        let read = value(replayed.file(), &path, "breakType");
        assert_eq!(read.as_deref(), Some(kind));
    }
}

/// `file` with a paragraph after the others.
fn with_paragraph(file: &File, content: &str) -> File {
    with_member(file, DOCUMENT, &|xml| {
        let paragraph = format!("<w:p>{content}</w:p><w:sectPr");
        assert_eq!(xml.matches("<w:sectPr").count(), 1, "{xml}");
        xml.replace("<w:sectPr", &paragraph)
    })
}

fn with_member(file: &File, member: &str, update: &dyn Fn(&str) -> String) -> File {
    let bytes = file.to_bytes().unwrap();
    let mut archive = zip::ZipArchive::new(std::io::Cursor::new(bytes)).unwrap();
    let mut writer = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()));
    for index in 0..archive.len() {
        let mut entry = archive.by_index(index).unwrap();
        let name = entry.name().unwrap().into_owned();
        let mut bytes = Vec::new();
        std::io::Read::read_to_end(&mut entry, &mut bytes).unwrap();
        if name == member {
            bytes = update(std::str::from_utf8(&bytes).unwrap()).into_bytes();
        }
        writer
            .start_file(name, zip::write::SimpleFileOptions::default())
            .unwrap();
        std::io::Write::write_all(&mut writer, &bytes).unwrap();
    }
    litchi_ops::open_bytes(writer.finish().unwrap().into_inner()).unwrap()
}

#[test]
fn a_break_beside_one_in_alternate_content_is_not_confused_with_it() {
    let inner = concat!(
        r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" "#,
        r#"xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">"#,
        r#"<mc:Choice Requires="wps"><w:br/></mc:Choice><mc:Fallback><w:br/></mc:Fallback>"#,
        "</mc:AlternateContent>"
    );
    for run in [
        format!(r#"<w:r><w:t>a</w:t>{inner}<w:br w:type="page"/></w:r>"#),
        format!(r#"<w:r><w:br w:type="page"/>{inner}</w:r>"#),
    ] {
        let file = with_paragraph(&sample(), &run);
        let before = part(&file, DOCUMENT);
        let paths: Vec<_> = ["/body/p[2]/break[1]", "/body/p[2]/break[2]"]
            .into_iter()
            .filter(|path| file.get(*path).is_ok())
            .collect();
        assert!(!paths.is_empty());
        for path in paths {
            let error = file.set(path, props(&[("breakType", "column")]));
            assert_eq!(error.unwrap_err().code(), Code::UnsupportedCapability);
        }
        assert_eq!(part(&file, DOCUMENT), before);
        // The breaks of the next run are not affected.
        let two = with_paragraph(&sample(), &format!("{run}<w:r><w:br/></w:r>"));
        let last = (1..=3)
            .map(|n| format!("/body/p[2]/break[{n}]"))
            .rfind(|path| two.get(path.as_str()).is_ok())
            .unwrap();
        let set = two
            .set(last.as_str(), props(&[("breakType", "column")]))
            .unwrap();
        let expected = part(&two, DOCUMENT).replace(
            "<w:r><w:br/></w:r>",
            r#"<w:r><w:br w:type="column"/></w:r>"#,
        );
        assert_eq!(part(&set, DOCUMENT), expected);
    }
}

#[test]
fn a_carriage_return_in_text_does_not_move_a_break_on_replay() {
    let run = concat!(
        r#"<w:r><w:t xml:space="preserve">q&#13;w</w:t></w:r>"#,
        r#"<w:r><w:br w:type="page"/></w:r>"#
    );
    let file = with_paragraph(&sample(), run);
    let dump = file.dump().unwrap();
    let blank = litchi_ops::create(FileFormat::Docx).unwrap();
    let replayed = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
    let xml = part(replayed.file(), DOCUMENT);
    // The type is either on the last break or named as lost.
    let typed = xml.find(r#"<w:br w:type="page"/>"#);
    match typed {
        Some(at) => assert!(!xml[at + 1..].contains("<w:t"), "{xml}"),
        None => assert!(!dump.warnings().is_empty()),
    }
}

#[test]
fn a_malformed_svg_names_the_source() {
    for (svg, data) in [
        // `<svg xmlns="http://www.w3.org/2000/svg"><g></svg>`
        (
            "an open element",
            "PHN2ZyB4bWxucz0iaHR0cDovL3d3dy53My5vcmcvMjAwMC9zdmciPjxnPjwvc3ZnPg==",
        ),
        // `<svg xmlns="http://www.w3.org/2000/svg">`
        (
            "an open root",
            "PHN2ZyB4bWxucz0iaHR0cDovL3d3dy53My5vcmcvMjAwMC9zdmciPg==",
        ),
        // `<!DOCTYPE svg><svg xmlns="http://www.w3.org/2000/svg"/>`
        (
            "a DTD",
            "PCFET0NUWVBFIHN2Zz48c3ZnIHhtbG5zPSJodHRwOi8vd3d3LnczLm9yZy8yMDAwL3N2ZyIvPg==",
        ),
    ] {
        let source = format!("data:image/svg+xml;base64,{data}");
        for inputs in [
            &[("src", source.as_str())][..],
            &[("src", &source), ("fallback", PNG)],
        ] {
            let error = try_add(&sample(), "/body/p[1]", "picture", inputs).unwrap_err();
            assert_eq!(error.code(), Code::InvalidValue, "{svg}");
            assert_eq!(error.property_wire(), Some("src"), "{svg}");
        }
    }
}

#[test]
fn undo_restores_the_file() {
    let file = add(
        &picture(&[]),
        "/body/p[1]",
        "break",
        &[("breakType", "page")],
    );
    let before = file.to_bytes().unwrap();
    let source = [
        ("src", SVG),
        ("fallback", PNG),
        ("link", "https://example.org/"),
        ("decorative", "true"),
        ("effectExtent", "1,2,3,4"),
    ];
    let node = NewNode::wire("picture").with_props(props(&source)).unwrap();
    let commits = [
        file.edit(|tx| tx.add("/body/p[1]", node).map(drop)),
        file.edit(|tx| tx.set(PICTURE, props(&[("decorative", "true")])).map(drop)),
        file.edit(|tx| {
            tx.set("/body/p[1]/break[1]", props(&[("breakType", "column")]))
                .map(drop)
        }),
    ];
    for commit in commits {
        let commit = commit.unwrap();
        assert_ne!(commit.file().to_bytes().unwrap(), before);
        let undone = commit.patch().inverse().apply(commit.file()).unwrap();
        assert_eq!(undone.to_bytes().unwrap(), before);
    }
}

#[test]
fn picture_details_follow_the_drawing_and_its_embedded_fallback() {
    let file = add(
        &sample(),
        "/body/p[1]",
        "picture",
        &[("src", SVG), ("fallback", PNG)],
    );
    for file in [
        file.clone(),
        litchi_ops::open_bytes(file.to_bytes().unwrap()).unwrap(),
    ] {
        assert_eq!(value(&file, PICTURE, "id").as_deref(), Some("1"));
        assert_eq!(
            value(&file, PICTURE, "contentType").as_deref(),
            Some("image/png")
        );
        assert_eq!(value(&file, PICTURE, "fileSize").as_deref(), Some("75"));
        let nodes = file
            .query("picture[fileSize=75]")
            .unwrap()
            .collect::<litchi_ops::Result<Vec<_>>>()
            .unwrap();
        assert_eq!(nodes.len(), 1);
    }
}

#[test]
fn surrounding_content_releases_only_discarded_objects_in_both_batch_modes() {
    let file = add(&sample(), "/body", "p", &[("text", "kept")]);
    let file = add(&file, "/body/p[1]", "picture", &[("src", PNG)]);
    let file = add(&file, "/body/p[1]", "chart", &[("data", "Secrets:4711,5")]);
    let file = add(&file, "/body/p[1]", "footnote", &[("text", "Private note")]);
    let original = file.to_bytes().unwrap();
    let items = litchi_ops::batch::from_bytes(
        br#"[{"command":"set","path":"/body/p[1]","props":{"text":"changed"}},
        {"command":"remove","path":"/body/p[1]/r[3]"},
        {"command":"remove","path":"/body/p[1]/r[2]"}]"#,
        &Default::default(),
    )
    .unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let source = litchi_ops::open_bytes(original.clone()).unwrap();
        let text_only = source.batch(&items[..1], mode).unwrap();
        assert!(part(text_only.file(), DOCUMENT).contains("footnoteReference"));
        assert_eq!(names(text_only.file()), names(&source));
        let commit = source.batch(&items, mode).unwrap();
        let after = commit.file();
        assert!(matches!(after, File::Docx(doc) if doc.is_source_backed()));
        assert!(after.text().unwrap().contains("changed"));
        assert!(part(after, "word/footnotes.xml").contains("Private note"));
        assert!(
            !names(after)
                .iter()
                .any(|name| name.starts_with("word/media/")
                    || name.starts_with("word/charts/")
                    || name.starts_with("word/embeddings/"))
        );
        let reopened = litchi_ops::open_bytes(after.to_bytes().unwrap()).unwrap();
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(&reopened)
                .unwrap()
                .to_bytes()
                .unwrap(),
            original
        );
    }
}

#[test]
fn surrounding_content_removal_covers_paragraphs_runs_tables_and_rows() {
    let picture = picture(&[]);
    for key in ["/body/p[1]", "/body/p[1]/r[2]"] {
        let after = picture.remove(key).unwrap();
        assert!(
            !names(&after).contains(&"word/media/image1.png".into()),
            "{key}"
        );
    }
    let table = add(&sample(), "/body", "table", &[("rows", "2"), ("cols", "2")]);
    let table = add(
        &table,
        "/body/tbl[1]/tr[1]/tc[1]/p[1]",
        "picture",
        &[("src", PNG)],
    );
    for key in ["/body/tbl[1]", "/body/tbl[1]/tr[1]"] {
        let after = table.remove(key).unwrap();
        assert!(
            !names(&after).contains(&"word/media/image1.png".into()),
            "{key}"
        );
    }
}

#[test]
fn surrounding_content_removes_embedded_files_and_preserves_other_objects() {
    let bytes = include_bytes!("../../../test-data/microsoft-office/word/word-visual-objects.docx");
    let book = litchi_ops::open_bytes(bytes.to_vec()).unwrap();
    let after = book.remove("/body/p[7]").unwrap();
    let entries = names(&after);
    assert!(!entries.contains(&"word/embeddings/Microsoft_Excel_Worksheet.xlsx".into()));
    assert!(entries.contains(&"word/embeddings/Microsoft_Excel_Worksheet1.xlsx".into()));
    assert!(entries.contains(&"word/media/image1.jpg".into()));
}

#[test]
fn surrounding_content_removes_only_the_discarded_sections_header() {
    let bytes = include_bytes!("../../../test-data/ooxml/docx/Headers.docx");
    let source = litchi_ops::open_bytes(bytes.to_vec()).unwrap();
    let after = source.remove("/section[1]").unwrap();
    let entries = names(&after);
    assert!(!entries.contains(&"word/header1.xml".into()));
    assert!(entries.contains(&"word/header2.xml".into()));
}

fn shared_picture() -> File {
    let file = picture(&[]);
    let xml = part(&file, DOCUMENT);
    let drawing = &xml
        [xml.find("<w:drawing").unwrap()..xml.find("</w:drawing>").unwrap() + "</w:drawing>".len()];
    with_paragraph(&file, &format!("<w:r>{drawing}</w:r>"))
}

#[test]
fn source_picture_removals_keep_live_parts_and_replay_from_the_archive() {
    let shared = shared_picture();
    let two = add(&shared, "/body/p[2]", "picture", &[("src", PNG)]);
    let original = two.to_bytes().unwrap();
    let items = litchi_ops::batch::from_bytes(
        br#"[{"command":"remove","path":"/body/p[1]/picture[1]"},
            {"command":"set","path":"/body/p[1]","props":{"text":"kept"}},
            {"command":"remove","path":"/body/p[2]/picture[2]"},
            {"command":"remove","path":"/body/p[2]"}]"#,
        &Default::default(),
    )
    .unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        for (count, images) in [(1, 2), (3, 1), (4, 0)] {
            let source = litchi_ops::open_bytes(original.clone()).unwrap();
            let commit = source.batch(&items[..count], mode).unwrap();
            let file = commit.file();
            assert!(matches!(file, File::Docx(doc) if doc.is_source_backed()));
            assert_eq!(
                names(file)
                    .iter()
                    .filter(|n| n.starts_with("word/media/"))
                    .count(),
                images
            );
            if count > 1 {
                assert!(file.text().unwrap().contains("kept"));
            }
            let bytes = file.to_bytes().unwrap();
            let opened = litchi_ops::open_bytes(bytes.clone()).unwrap();
            let undone = commit.patch().inverse().apply(&opened).unwrap();
            assert_eq!(undone.to_bytes().unwrap(), original);
            assert_eq!(
                commit.patch().apply(&undone).unwrap().to_bytes().unwrap(),
                bytes
            );
        }
    }
}

#[test]
fn accepting_a_tracked_picture_removal_keeps_the_source_archive() {
    let file = add(&picture(&[]), "/body", "p", &[("text", "kept")]);
    let tracked = litchi_ops::batch::from_bytes(
        br#"[{"command":"remove","path":"/body/p[1]","props":{"revision.author":"Ada","revision.type":"del"}}]"#,
        &Default::default(),
    ).unwrap();
    let pending = file.batch(&tracked, BatchMode::Atomic).unwrap();
    let bytes = pending.file().to_bytes().unwrap();
    let source = litchi_ops::open_bytes(bytes.clone()).unwrap();
    let commit = source
        .edit(|edit| edit.set("/revision", props(&[("action", "accept")])))
        .unwrap();
    assert!(matches!(commit.file(), File::Docx(doc) if doc.is_source_backed()));
    assert!(
        !names(commit.file())
            .iter()
            .any(|n| n.starts_with("word/media/"))
    );
    let reopened = litchi_ops::open_bytes(commit.file().to_bytes().unwrap()).unwrap();
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(&reopened)
            .unwrap()
            .to_bytes()
            .unwrap(),
        bytes
    );
}

#[test]
fn source_removal_preserves_the_other_drawing_and_chart() {
    let bytes = include_bytes!("../../../test-data/microsoft-office/word/word-visual-objects.docx");
    let original = litchi_ops::open_bytes(bytes.to_vec()).unwrap();
    let file = original.remove("/body/p[3]/picture[1]").unwrap();
    assert!(matches!(&file, File::Docx(doc) if doc.is_source_backed()));
    assert_eq!(
        value(&file, "/body/p[9]/chart[1]", "chartType").as_deref(),
        Some("doughnut")
    );
    let dir = tempfile::tempdir().unwrap();
    let output = dir.path().join("remaining.png");
    file.extract(
        "/body/p[4]/picture[1]",
        &output,
        litchi_ops::Overwrite::Refuse,
    )
    .unwrap();
    assert!(std::fs::read(output).unwrap().starts_with(b"\x89PNG"));
    let members = names(&file);
    assert!(!members.contains(&"word/media/image1.jpg".into()));
    assert!(members.contains(&"word/media/image2.png".into()));
}

#[test]
fn consecutive_picture_paragraph_removals_publish_once() {
    let mut file = sample();
    for index in 2..=9 {
        file = add(&file, "/body", "p", &[("text", "photo")]);
        file = add(
            &file,
            &format!("/body/p[{index}]"),
            "picture",
            &[("src", PNG)],
        );
    }
    let source = litchi_ops::open_bytes(file.to_bytes().unwrap()).unwrap();
    let commit = source
        .edit(|edit| {
            for _ in 0..8 {
                edit.remove("/body/p[2]")?;
            }
            Ok(())
        })
        .unwrap();
    assert_eq!(commit.diagnostics().commits(), 1);
    assert_eq!(commit.file().text().unwrap(), "one");
    assert!(
        !names(commit.file())
            .iter()
            .any(|n| n.starts_with("word/media/"))
    );
}

#[test]
fn raster_replacement_drops_only_the_last_use_and_is_repeatable() {
    let bytes = include_bytes!("../../../test-data/microsoft-office/word/word-visual-objects.docx");
    let source = litchi_ops::open_bytes(bytes.to_vec()).unwrap();
    let path = "/body/p[3]/picture[1]";
    let keys = [("src", PNG), ("alt", "Replacement")];
    for order in [keys, [keys[1], keys[0]]] {
        let commit = source.edit(|edit| edit.set(path, props(&order))).unwrap();
        let file = commit.file();
        assert_eq!(value(file, path, "alt").as_deref(), Some("Replacement"));
        assert!(!names(file).contains(&"word/media/image1.jpg".into()));
        assert!(!part(file, "word/_rels/document.xml.rels").contains("image1.jpg"));
        let saved = file.to_bytes().unwrap();
        let reopened = litchi_ops::open_bytes(saved.clone()).unwrap();
        assert_eq!(
            reopened
                .set(path, props(&order))
                .unwrap()
                .to_bytes()
                .unwrap(),
            saved
        );
        let undo = commit.patch().inverse().apply(&reopened).unwrap();
        assert_eq!(undo.to_bytes().unwrap(), bytes.as_slice());
        assert_eq!(
            commit.patch().apply(&undo).unwrap().to_bytes().unwrap(),
            saved
        );
    }
}

#[test]
fn a_replaced_picture_can_share_its_original_with_another_paragraph() {
    let other = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAABgAAAAYCAIAAABvFaqvAAAAHklEQVR4nGNgYPhPJTRq0KhBowaNGjRq0KhBA24QAIj/Pd8vm/oqAAAAAElFTkSuQmCC";
    let commands = format!(
        r#"[{{"command":"set","path":"{PICTURE}","props":{{"src":"{other}"}}}},
        {{"command":"set","path":"/body/p[2]/picture[1]","props":{{"src":"{other}"}}}},
        {{"command":"set","path":"{PICTURE}","props":{{"src":"{PNG}"}}}}]"#
    );
    let items = litchi_ops::batch::from_bytes(commands.as_bytes(), &Default::default()).unwrap();
    let source = shared_picture();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let first = source.batch(&items[..1], mode).unwrap();
        assert!(names(first.file()).contains(&"word/media/image1.png".into()));
        let both = source.batch(&items[..2], mode).unwrap();
        assert!(!names(both.file()).contains(&"word/media/image1.png".into()));
        let back = source.batch(&items, mode).unwrap();
        assert_eq!(
            value(back.file(), PICTURE, "fileSize").as_deref(),
            Some("75")
        );
        assert_eq!(
            names(back.file())
                .iter()
                .filter(|n| n.starts_with("word/media/"))
                .count(),
            2
        );
    }
}

#[test]
fn a_picture_with_a_damaged_checksum_can_be_replaced() {
    let mut bytes = picture(&[]).to_bytes().unwrap();
    let name = b"word/media/image1.png";
    let found: Vec<_> = (0..bytes.len() - name.len())
        .filter(|&i| bytes[i..].starts_with(name))
        .collect();
    // The checksum stands 16 bytes before the name in the local header and
    // 30 bytes before it in the central directory.
    let [local, central] = found[..] else {
        panic!("expected two headers, found {}", found.len())
    };
    bytes[local - 16] ^= 1;
    bytes[central - 30] ^= 1;
    let source = litchi_ops::open_bytes(bytes).unwrap();
    let dir = tempfile::tempdir().unwrap();
    let output = dir.path().join("damaged.png");
    assert!(
        source
            .extract(PICTURE, &output, litchi_ops::Overwrite::Refuse)
            .is_err()
    );
    let after = source.set(PICTURE, props(&[("src", PNG)])).unwrap();
    assert_eq!(value(&after, PICTURE, "fileSize").as_deref(), Some("75"));
}

#[test]
fn replacing_a_picture_keeps_an_image_named_with_a_character_reference() {
    let source = with_member(&shared_picture(), DOCUMENT, &|xml| {
        let at = xml.rfind(r#"r:embed="r"#).unwrap() + r#"r:embed=""#.len();
        format!("{}&#x72;{}", &xml[..at], &xml[at + 1..])
    });
    let image = names(&source)
        .into_iter()
        .find(|n| n.starts_with("word/media/"))
        .unwrap();
    let other = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAABgAAAAYCAIAAABvFaqvAAAAHklEQVR4nGNgYPhPJTRq0KhBowaNGjRq0KhBA24QAIj/Pd8vm/oqAAAAAElFTkSuQmCC";
    let after = source.set(PICTURE, props(&[("src", other)])).unwrap();
    assert!(names(&after).contains(&image));
    let second = "/body/p[2]/picture[1]";
    assert_eq!(value(&after, second, "fileSize").as_deref(), Some("75"));
}

#[test]
fn source_removal_keeps_opaque_relationship_markup() {
    const RELS: &str = "word/_rels/document.xml.rels";
    let source = with_member(&picture(&[]), RELS, &|xml| {
        xml.replace(
            "</Relationships>",
            "<!-- other producer --></Relationships>",
        )
    });
    let after = source.remove(PICTURE).unwrap();
    assert!(matches!(&after, File::Docx(doc) if doc.is_source_backed()));
    let xml = part(&after, RELS);
    assert!(xml.contains("<!-- other producer -->"));
    assert!(!xml.contains("image1.png"));
}

#[test]
fn an_owning_edit_after_removals_does_not_restore_deleted_links() {
    let file = add(&picture(&[]), "/body", "p", &[("text", "note")]);
    let file = add(&file, "/body/p[1]", "chart", &[("data", "Old:42,7")]);
    let file = add(&file, "/body/p[2]", "footnote", &[("text", "Old note")]);
    let source = litchi_ops::open_bytes(file.to_bytes().unwrap()).unwrap();
    let items = litchi_ops::batch::from_bytes(
        br#"[{"command":"remove","path":"/body/p[1]"},
             {"command":"remove","path":"/footnotes/footnote[1]"}]"#,
        &Default::default(),
    )
    .unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let before = source.batch(&items[..1], mode).unwrap();
        assert!(matches!(before.file(), File::Docx(doc) if doc.is_source_backed()));
        let after = source.batch(&items, mode).unwrap();
        for name in ["word/_rels/document.xml.rels", "[Content_Types].xml"] {
            assert_eq!(part(after.file(), name), part(before.file(), name));
        }
    }
}
