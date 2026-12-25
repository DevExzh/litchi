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
        assert!(new(key, "rtl").contains("<w:bidi/>"), "{key}");
        assert!(!new(key, "ltr").contains("w:bidi"), "{key}");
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
