//! The story references and their parts travel together through a JSON batch.
#![cfg(feature = "docx")]
use litchi_core::FileFormat;
use litchi_ops::{BatchMode, File};
use std::io::{Cursor, Read};

fn sample(name: &str) -> File {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data")
        .join(name);
    litchi_ops::open(path).unwrap()
}

fn replay(file: &File) -> File {
    let dump = file.dump().unwrap();
    let json = serde_json::to_vec(&dump).unwrap();
    let input = litchi_ops::batch::from_bytes(&json, &Default::default()).unwrap();
    let blank = litchi_ops::create(FileFormat::Docx).unwrap();
    let change = blank.batch(input, BatchMode::Atomic).unwrap();
    let copy = change.file();
    let original = change.patch().inverse().apply(copy).unwrap();
    assert_eq!(blank.to_bytes().unwrap(), original.to_bytes().unwrap());
    litchi_ops::open_bytes(copy.to_bytes().unwrap()).unwrap()
}

fn parts(file: &File, prefix: &str) -> Vec<Vec<u8>> {
    let mut zip = zip::ZipArchive::new(Cursor::new(file.to_bytes().unwrap())).unwrap();
    let mut parts = Vec::new();
    for i in 0..zip.len() {
        let mut part = zip.by_index(i).unwrap();
        if part.name().unwrap().starts_with(prefix) {
            let mut bytes = Vec::new();
            part.read_to_end(&mut bytes).unwrap();
            parts.push(bytes);
        }
    }
    parts.sort();
    parts
}

#[test]
fn section_headers_footer_fields_and_shared_images() {
    for (file, prefix) in [
        ("Headers.docx", "word/header"),
        ("FancyFoot.docx", "word/footer"),
        ("headerPic.docx", "word/media/"),
        ("headerFooter.docx", "word/header"),
    ] {
        let source = sample(&format!("ooxml/docx/{file}"));
        let copy = replay(&source);
        let expected = parts(&source, prefix);
        assert!(!expected.is_empty());
        assert_eq!(parts(&copy, prefix), expected, "{file}");
        assert_eq!(copy.text().unwrap(), source.text().unwrap(), "{file}");
    }
}

#[test]
fn first_and_even_keep_their_own_text_and_flags() {
    use litchi_ops::{Key, NewNode};
    let mut file = litchi_ops::create(FileFormat::Docx).unwrap();
    for role in ["header", "footer"] {
        for kind in ["default", "first", "even"] {
            let node = NewNode::wire(role)
                .prop(Key::wire("type"), kind)
                .prop(Key::wire("text"), format!("{kind} {role}"))
                .prop(Key::wire("bold"), true);
            file = file.add("/", node).unwrap().file;
        }
    }
    let copy = replay(&file);
    for prefix in ["word/header", "word/footer"] {
        assert_eq!(parts(&copy, prefix), parts(&file, prefix));
    }
    for (path, name) in [("/", "evenAndOddHeaders"), ("/section[1]", "titlePage")] {
        assert!(
            copy.get(path)
                .unwrap()
                .view()
                .format()
                .unwrap()
                .any(|p| p.key() == name && p.to_string() == "true")
        );
    }
}

#[test]
fn default_language_precedes_the_story_import_and_replays_in_both_modes() {
    use litchi_ops::Key;
    let source = sample("ooxml/docx/Headers.docx")
        .set("/", litchi_ops::props! {Key::wire("locale") => "fr-CA"})
        .unwrap();
    let dump = source.dump().unwrap();
    assert_eq!(
        dump.items().last().unwrap().kind.as_deref(),
        Some("wordStories")
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let file = litchi_ops::create(FileFormat::Docx)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap()
            .into_file();
        assert_eq!(parts(&file, "word/header"), parts(&source, "word/header"));
        assert!(
            file.get("/")
                .unwrap()
                .view()
                .format()
                .unwrap()
                .any(|p| p.key() == "locale" && p.to_string() == "fr-CA")
        );
    }
}

#[test]
fn story_import_is_atomic_and_names_its_item() {
    let source = sample("ooxml/docx/Headers.docx");
    let mut items = source.dump().unwrap().items().to_vec();
    let n = items.len() - 1;
    assert_eq!(items[n].kind.as_deref(), Some("wordStories"));
    items[n]
        .props
        .as_mut()
        .unwrap()
        .push(litchi_ops::Key::wire("section"), "<w:sectPr/>");
    let blank = litchi_ops::create(FileFormat::Docx).unwrap();
    assert_eq!(
        blank.batch(&items, BatchMode::Atomic).unwrap_err().item(),
        Some(n)
    );
    let best = blank.batch(&items, BatchMode::BestEffort).unwrap();
    assert!(parts(best.file(), "word/header").is_empty());
    assert!(matches!(
        best.value()[n],
        litchi_ops::batch::ItemResult::Failed(_)
    ));
}

#[test]
fn one_copy_of_the_picture_across_three_headers() {
    let source = sample("word/watermarks/picture.docx");
    let dump = source.dump().unwrap();
    let entries = dump.items().last().unwrap().props.as_ref().unwrap();
    assert_eq!(
        entries
            .iter()
            .filter(|(k, _)| k.as_str().starts_with("media/"))
            .count(),
        1
    );
    let copy = replay(&source);
    assert_eq!(parts(&copy, "word/media/"), parts(&source, "word/media/"));
    assert_eq!(parts(&copy, "word/header"), parts(&source, "word/header"));
}

#[test]
fn tables_and_drawings_in_a_header_keep_their_markup() {
    let source = sample("libreoffice-core/sw/qa/writerfilter/dmapper/data/alt-chunk-header.docx");
    let copy = replay(&source);
    for prefix in ["word/header", "word/footer", "word/media/"] {
        assert_eq!(parts(&copy, prefix), parts(&source, prefix));
    }
}

#[test]
fn note_and_comment_ranges_survive_in_paragraphs_and_table_cells() {
    for (file, part, mark) in [
        ("footnotes.docx", "footnotes", "footnoteReference"),
        ("table_footnotes.docx", "footnotes", "footnoteReference"),
        ("endnotes.docx", "endnotes", "endnoteReference"),
        ("testComment.docx", "comments", "commentReference"),
    ] {
        let source = sample(&format!("ooxml/docx/{file}"));
        let copy = replay(&source);
        let prefix = format!("word/{part}.");
        let expected = parts(&source, &prefix);
        assert!(!expected.is_empty());
        assert_eq!(parts(&copy, &prefix), expected, "{file}");
        let contents = |file: &File| {
            String::from_utf8(parts(file, "word/document.xml").pop().unwrap()).unwrap()
        };
        let a = contents(&source);
        let b = contents(&copy);
        let tag = format!("<w:{mark} ");
        assert_eq!(a.matches(&tag).count(), b.matches(&tag).count());
        let id = a
            .split_once(&tag)
            .unwrap()
            .1
            .split_once('>')
            .unwrap()
            .0
            .trim_end_matches('/');
        assert!(b.contains(&format!("{tag}{id}")), "{file}");
        assert_eq!(source.text().unwrap(), copy.text().unwrap());
    }
}

#[test]
fn embedded_files_keep_their_preview_and_their_place() {
    let source = sample("poi/test-data/document/EmbeddedDocument.docx");
    let copy = replay(&source);
    for prefix in ["word/embeddings/", "word/media/"] {
        let before = parts(&source, prefix);
        assert!(!before.is_empty());
        assert_eq!(parts(&copy, prefix), before);
    }
    assert_eq!(source.text().unwrap(), copy.text().unwrap());
    let mut count = 0;
    let xml = String::from_utf8(parts(&copy, "word/document.xml").pop().unwrap()).unwrap();
    for tag in xml.split('<') {
        count += usize::from(tag.starts_with("o:OLEObject"));
    }
    assert_eq!(count, 1);
}

#[test]
fn links_fields_bookmarks_and_controls_stay_in_reading_order() {
    for (path, tags) in [
        ("ooxml/docx/Hyperlink.docx", &["hyperlink"][..]),
        (
            "microsoft-office/word/word-legacy-form.docx",
            &["ffData", "fldChar", "bookmarkStart"][..],
        ),
        (
            "microsoft-office/word/word-math-navigation.docx",
            &["fldChar", "bookmarkStart", "sdt"][..],
        ),
        (
            "microsoft-office/word/word-review-controls.docx",
            &["fldSimple", "commentReference"][..],
        ),
    ] {
        let source = sample(path);
        let copy = replay(&source);
        let sequence = |file: &File| {
            let xml = String::from_utf8(parts(file, "word/document.xml").pop().unwrap()).unwrap();
            xml.split("<w:")
                .filter_map(|s| s.split([' ', '>', '/']).next())
                .filter(|s| tags.contains(s))
                .map(str::to_owned)
                .collect::<Vec<_>>()
        };
        let marks = sequence(&source);
        assert!(tags.iter().all(|t| marks.iter().any(|m| m == t)), "{path}");
        assert_eq!(sequence(&copy), marks, "{path}");
    }
}

#[test]
fn a_chart_does_not_cost_its_neighbouring_bookmark() {
    let file = sample("poi/test-data/document/61745.docx");
    let dump = file.dump().unwrap();
    assert_eq!(
        dump.warnings()
            .iter()
            .filter(|w| w.message().contains("charts"))
            .count(),
        1
    );
    let copy = replay(&file);
    let xml = String::from_utf8(parts(&copy, "word/document.xml").pop().unwrap()).unwrap();
    assert!(xml.contains("<w:bookmarkStart"));
    // The bookmark travels with the first paragraph in the story import.
    // The separate chart in the following paragraph still has its own add.
    assert!(copy.get("/body/p[1]/chart[1]").is_err());
    assert_eq!(copy.query("chart").unwrap().count(), 1);
    let chart = copy.get("/body/p[2]/chart[1]").unwrap();
    assert!(
        chart
            .view()
            .format()
            .unwrap()
            .any(|p| p.key() == "name" && p.to_string() == "Chart 1")
    );
}

#[test]
fn repeated_dumps_keep_relationship_ids_and_namespace_declarations_stable() {
    for name in ["table_footnotes.docx", "Headers.docx", "headerPic.docx"] {
        let file = sample(&format!("ooxml/docx/{name}"));
        let first = file.dump().unwrap();
        let copy = replay(&file);
        let second = copy.dump().unwrap();
        assert_eq!(first.items().last(), second.items().last(), "{name}");
    }
}

#[path = "docx_story_dumps/positions.rs"]
mod positions;

fn blank() -> File {
    litchi_ops::create(FileFormat::Docx).unwrap()
}

fn import(props: serde_json::Value) -> Vec<litchi_ops::BatchItem<'static>> {
    let json = serde_json::json!([
        {"command":"meta", "dumpVersion":2},
        {"command":"import", "type":"wordStories", "path":"/", "props":props}
    ]);
    litchi_ops::batch::from_bytes(&json.to_string().into_bytes(), &Default::default())
        .unwrap()
        .into_iter()
        .map(litchi_ops::BatchItem::into_owned)
        .collect()
}

fn modify(file: &File, part_name: &str, change: impl Fn(&str) -> String) -> File {
    use std::io::Write;
    let mut zip = zip::ZipArchive::new(Cursor::new(file.to_bytes().unwrap())).unwrap();
    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for i in 0..zip.len() {
        let mut part = zip.by_index(i).unwrap();
        let name = part.name().unwrap().into_owned();
        if name == part_name {
            let mut source = String::new();
            part.read_to_string(&mut source).unwrap();
            writer
                .start_file(name, zip::write::SimpleFileOptions::default())
                .unwrap();
            writer.write_all(change(&source).as_bytes()).unwrap();
        } else {
            writer.raw_copy_file(part).unwrap();
        }
    }
    litchi_ops::open_bytes(writer.finish().unwrap().into_inner()).unwrap()
}

const NS: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#;
fn paragraph(text: &str) -> String {
    format!(r#"<w:p {NS}><w:r><w:t>{text}</w:t></w:r></w:p>"#)
}

#[path = "docx_story_dumps/staged.rs"]
mod staged;

#[path = "docx_story_dumps/lists.rs"]
mod lists;

#[path = "docx_story_dumps/ids.rs"]
mod ids;

#[path = "docx_story_dumps/admission.rs"]
mod admission;

#[path = "docx_story_dumps/loss.rs"]
mod loss;

#[path = "docx_story_dumps/strict.rs"]
mod strict;

#[path = "docx_story_dumps/water.rs"]
mod water;

#[path = "docx_story_dumps/discovery.rs"]
mod discovery;

#[path = "docx_story_dumps/history.rs"]
mod history;
#[path = "docx_story_dumps/payloads.rs"]
mod payloads;

#[path = "docx_story_dumps/body.rs"]
mod body;

#[path = "docx_story_dumps/frames.rs"]
mod frames;

#[test]
fn a_control_emptied_in_a_header_footer_or_note_replays_with_its_paragraph() {
    use litchi_ops::{Key, NewNode};
    let base = blank()
        .add(
            "/body",
            NewNode::wire("paragraph").prop(Key::wire("text"), "Anchor"),
        )
        .unwrap()
        .file;
    for (kind, parent, part) in [
        ("header", "/", "word/header1.xml"),
        ("footer", "/", "word/footer1.xml"),
        ("footnote", "/body/p[1]", "word/footnotes.xml"),
        ("endnote", "/body/p[1]", "word/endnotes.xml"),
    ] {
        let added = base
            .add(parent, NewNode::wire(kind).prop(Key::wire("text"), "Keep"))
            .unwrap();
        let file = modify(&added.file, part, |xml| {
            let mut out = xml.to_owned();
            let at = xml.rfind("</w:p>").unwrap() + "</w:p>".len();
            out.insert_str(at, "<w:sdt><w:sdtContent><w:p><w:r><w:t>Drop</w:t></w:r></w:p></w:sdtContent></w:sdt><w:p/>");
            out
        });
        let removed = file
            .remove(format!("{}/sdt[1]/p[1]", added.path).as_str())
            .unwrap();
        let xml = String::from_utf8(parts(&removed, part).pop().unwrap()).unwrap();
        assert!(xml.contains("<w:sdtContent><w:p/></w:sdtContent>"), "{xml}");
        assert_eq!(parts(&replay(&removed), part), parts(&removed, part));
    }
}

#[path = "docx_story_dumps/styles.rs"]
mod styles;

#[path = "docx_story_dumps/targets.rs"]
mod targets;
