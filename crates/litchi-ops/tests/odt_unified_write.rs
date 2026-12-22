//! Unified ODT writes: set, add, remove, move, swap,
//! metadata, create, save and coalesced batches over the leaf body edits.

#![cfg(feature = "odt")]

use litchi_core::FileFormat;
use litchi_ops::{Code, File, NewNode, Placement, open_bytes, props};

fn fixture(name: &str) -> Vec<u8> {
    std::fs::read(
        std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/odf")
            .join(name),
    )
    .expect("read fixture")
}

fn open(name: &str) -> File {
    open_bytes(fixture(name)).expect("open ODT")
}

fn reopen(file: &File) -> File {
    open_bytes(file.to_bytes().expect("publish")).expect("reopen")
}

fn text(file: &File, path: &str) -> String {
    file.get(path)
        .expect("path")
        .view()
        .text()
        .expect("text")
        .unwrap_or_default()
        .into_owned()
}

fn prop(file: &File, path: &str, key: &str) -> Option<String> {
    let node = file.get(path).expect("path");
    let format = node.view().format().expect("format");
    format
        .into_iter()
        .find(|prop| prop.key() == key)
        .map(|prop| prop.to_string())
}

#[test]
fn paragraph_text_and_formatting_round_trip() {
    let file = open("corpus/writer-paragraph-styles.odt");
    let before = file.to_bytes().unwrap();
    let file = file
        .set(
            "/body/p[2]",
            props! { litchi_ops::Key::wire("text") => "Replaced  text", litchi_ops::Key::wire("align") => "center", litchi_ops::Key::wire("bold") => true },
        )
        .unwrap();
    let file = reopen(&file);
    assert_eq!(text(&file, "/body/p[2]"), "Replaced  text");
    assert_eq!(
        prop(&file, "/body/p[2]", "align").as_deref(),
        Some("center")
    );
    assert_eq!(prop(&file, "/body/p[2]", "bold").as_deref(), Some("true"));
    // The first paragraph kept its text.
    let original = open_bytes(before).unwrap();
    assert_eq!(text(&file, "/body/p[1]"), text(&original, "/body/p[1]"));
}

#[test]
fn run_formatting_wraps_character_data() {
    let file = open("corpus/writer-paragraph-styles.odt");
    let file = file
        .set(
            "/body/p[1]/r[1]",
            props! { litchi_ops::Key::wire("italic") => true, litchi_ops::Key::wire("size") => "14pt", litchi_ops::Key::wire("color") => "#FF0000" },
        )
        .unwrap();
    let file = reopen(&file);
    let run = "/body/p[1]/r[1]";
    assert_eq!(prop(&file, run, "italic").as_deref(), Some("true"));
    assert_eq!(prop(&file, run, "size").as_deref(), Some("14pt"));
    assert_eq!(prop(&file, run, "color").as_deref(), Some("#FF0000"));
    assert!(file.query("r[italic=true]").unwrap().count() >= 1);
}

#[test]
fn add_formatted_paragraphs_and_runs() {
    use litchi_ops::{Key, keys::paragraph};
    let file = open("corpus/writer-paragraph-styles.odt");
    let original = text(&file, "/body/p[1]");
    let added = file
        .add(
            "/body",
            NewNode::wire("p")
                .prop(Key::wire("style"), "Standard")
                .prop(Key::wire("text"), "Formula")
                .prop(Key::wire("align"), "right")
                .prop(Key::wire("spaceBefore"), "8pt")
                .prop(Key::wire("spaceAfter"), "6pt")
                .prop(Key::wire("indent"), "12pt")
                .prop(Key::wire("rightIndent"), "4pt")
                .prop(Key::wire("firstLineIndent"), "-3pt")
                .prop(Key::wire("lineSpacing"), "125%")
                .prop(Key::wire("keepNext"), true)
                .prop(paragraph::KEEP_LINES, true)
                .prop(paragraph::WIDOW_CONTROL, false)
                .prop(Key::wire("pageBreakBefore"), false)
                .prop(Key::wire("shading"), "#AABBCC")
                .prop(Key::wire("bold"), true)
                .prop(Key::wire("superscript"), true),
        )
        .unwrap();
    let paragraph = added.path.to_string();
    let run = added
        .file
        .add(
            paragraph.as_str(),
            NewNode::wire("r")
                .prop(Key::wire("text"), "2")
                .prop(Key::wire("subscript"), true)
                .prop(Key::wire("font"), "Liberation Serif")
                .prop(Key::wire("size"), "13pt")
                .prop(Key::wire("color"), "#123456")
                .prop(Key::wire("highlight"), "#FFEE00")
                .prop(Key::wire("bold"), false)
                .prop(Key::wire("italic"), true)
                .prop(Key::wire("underline"), true)
                .prop(Key::wire("strike"), true)
                .prop(Key::wire("caps"), false)
                .prop(Key::wire("smallcaps"), true),
        )
        .unwrap();
    let edited = reopen(&run.file);
    assert_eq!(text(&edited, "/body/p[1]"), original);
    for (key, value) in [
        ("style", "Standard"),
        ("align", "right"),
        ("spaceBefore", "8pt"),
        ("spaceAfter", "6pt"),
        ("indent", "12pt"),
        ("rightIndent", "4pt"),
        ("firstLineIndent", "-3pt"),
        ("lineSpacing", "125%"),
        ("keepNext", "true"),
        ("keepLines", "true"),
        ("widowControl", "false"),
        ("pageBreakBefore", "false"),
        ("shading", "#AABBCC"),
        ("bold", "true"),
        ("superscript", "true"),
    ] {
        assert_eq!(
            prop(&edited, &paragraph, key).as_deref(),
            Some(value),
            "{key}"
        );
    }
    let path = run.path.to_string();
    for (key, value) in [
        ("subscript", "true"),
        ("font", "Liberation Serif"),
        ("size", "13pt"),
        ("color", "#123456"),
        ("highlight", "#FFEE00"),
        ("bold", "false"),
        ("italic", "true"),
        ("underline", "true"),
        ("strike", "true"),
        ("caps", "false"),
        ("smallcaps", "true"),
    ] {
        assert_eq!(prop(&edited, &path, key).as_deref(), Some(value), "{key}");
    }
    let updated = edited
        .set(
            paragraph.as_str(),
            props! {
                paragraph::KEEP_LINES => false, paragraph::WIDOW_CONTROL => true
            },
        )
        .unwrap();
    let updated = reopen(&updated);
    assert_eq!(
        prop(&updated, &paragraph, "style").as_deref(),
        Some("Standard")
    );
    assert_eq!(
        prop(&updated, &paragraph, "keepNext").as_deref(),
        Some("true")
    );
    assert!(
        updated
            .query("p[keepLines=false][widowControl=true]")
            .unwrap()
            .any(|node| node.unwrap().path().to_string() == paragraph)
    );
}

#[test]
fn heading_pagination_keeps_the_outline_level_and_other_style_users() {
    use litchi_ops::keys::heading;
    let source = r#"<office:document office:mimetype="application/vnd.oasis.opendocument.text" office:version="1.3"
    xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
    xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:f="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0">
    <office:automatic-styles><style:style style:name="H" style:family="paragraph">
    <style:paragraph-properties f:widows="3" f:orphans="0" f:keep-together="auto"/>
    </style:style></office:automatic-styles><office:body><office:text>
    <text:h text:outline-level="3" text:style-name="H">Title</text:h>
    <text:p text:style-name="H">Body</text:p></office:text></office:body></office:document>"#;
    let file = open_bytes(source.as_bytes().to_vec()).unwrap();
    let path = "/body/h[1]";
    assert_eq!(prop(&file, path, "widowControl"), None);
    let edited = file
        .set(
            path,
            props! {
                heading::KEEP_LINES => true,
                heading::WIDOW_CONTROL => true,
                heading::SMALLCAPS => true
            },
        )
        .unwrap();
    let xml = String::from_utf8(edited.to_bytes().unwrap()).unwrap();
    assert!(xml.contains(r#"f:widows="2""#) && xml.contains(r#"f:orphans="2""#));
    assert!(xml.contains(r#"f:widows="3" f:orphans="0" f:keep-together="auto""#));
    let reopened = reopen(&edited);
    assert_eq!(prop(&reopened, path, "level").as_deref(), Some("3"));
    assert_eq!(prop(&reopened, path, "smallcaps").as_deref(), Some("true"));
    assert_eq!(
        prop(&reopened, "/body/p[1]", "keepLines").as_deref(),
        Some("false")
    );
}

#[test]
fn named_character_styles_on_plain_and_formatted_runs() {
    use litchi_ops::keys::run;
    let common = r#"<style:style style:name="Em" style:family="text"/><style:style style:name="Body" style:family="paragraph"/>"#;
    let file = ruby_doc(common, "", "A &amp; B");
    let before = file.to_bytes().unwrap();
    let path = "/body/p[1]/r[1]";
    for style in ["Body", "Unknown"] {
        assert_eq!(
            file.set(path, props! {run::STYLE => style})
                .unwrap_err()
                .code(),
            Code::InvalidValue
        );
        assert!(
            file.add("/body/p[1]", NewNode::wire("r").prop(run::STYLE, style))
                .is_err()
        );
    }
    assert_eq!(file.to_bytes().unwrap(), before);
    let file = file.set(path, props! {run::STYLE => "Em"}).unwrap();
    let added = file
        .add(
            "/body/p[1]",
            NewNode::wire("r")
                .prop(run::TEXT, "C")
                .prop(run::STYLE, "Em")
                .prop(run::SUPERSCRIPT, true),
        )
        .unwrap();
    let xml = String::from_utf8(added.file.to_bytes().unwrap()).unwrap();
    assert!(xml.contains(common));
    assert!(xml.contains(r#"<text:span text:style-name="Em">A &amp; B</text:span>"#));
    assert!(xml.contains(r#"style:parent-style-name="Em""#));
    let edited = reopen(&added.file);
    assert_eq!(prop(&edited, path, "style").as_deref(), Some("Em"));
    let path = added.path.to_string();
    assert_eq!(prop(&edited, &path, "style").as_deref(), Some("Em"));
    assert_eq!(prop(&edited, &path, "superscript").as_deref(), Some("true"));
}

#[test]
fn exact_noop_returns_the_source_bytes() {
    let source = fixture("corpus/writer-table.odt");
    let file = open_bytes(source.clone()).unwrap();
    let name = prop(&file, "/body/tbl[1]", "name").expect("table name");
    let unchanged = file
        .set(
            "/body/tbl[1]",
            props! { litchi_ops::Key::wire("name") => name.as_str() },
        )
        .unwrap();
    assert_eq!(unchanged.to_bytes().unwrap(), source);
    let commit = file.edit(|_| Ok(())).unwrap();
    assert!(!commit.diagnostics().changed());
    assert_eq!(commit.file().to_bytes().unwrap(), source);
}

#[test]
fn add_every_insertable_element() {
    let file = litchi_ops::create(FileFormat::Odt).expect("create ODT");
    let added = file
        .add(
            "/body",
            NewNode::wire("heading")
                .prop(litchi_ops::Key::wire("text"), "Title")
                .prop(litchi_ops::Key::wire("level"), 2),
        )
        .unwrap();
    assert_eq!(added.path.to_string(), "/body/h[1]");
    let file = added.file;
    let added = file
        .add(
            "/body",
            NewNode::wire("paragraph").prop(litchi_ops::Key::wire("text"), "First"),
        )
        .unwrap();
    assert_eq!(added.path.to_string(), "/body/p[1]");
    let file = added.file;
    let file = file
        .add(
            "/body",
            NewNode::wire("p")
                .prop(litchi_ops::Key::wire("text"), "Zeroth")
                .at(Placement::before("/body/p[1]").unwrap()),
        )
        .unwrap()
        .file;
    assert_eq!(text(&file, "/body/p[1]"), "Zeroth");
    assert_eq!(text(&file, "/body/p[2]"), "First");
    let file = file
        .add(
            "/body/p[2]",
            NewNode::wire("r")
                .prop(litchi_ops::Key::wire("text"), " bold tail")
                .prop(litchi_ops::Key::wire("bold"), true),
        )
        .unwrap()
        .file;
    let file = file
        .add(
            "/body/p[2]",
            NewNode::wire("hyperlink")
                .prop(litchi_ops::Key::wire("url"), "https://example.org/")
                .prop(litchi_ops::Key::wire("text"), "link"),
        )
        .unwrap()
        .file;
    let file = file
        .add(
            "/body/p[2]",
            NewNode::wire("bookmark").prop(litchi_ops::Key::wire("name"), "mark"),
        )
        .unwrap()
        .file;
    let file = file
        .add(
            "/body/p[2]",
            NewNode::wire("footnote").prop(litchi_ops::Key::wire("text"), "a note"),
        )
        .unwrap()
        .file;
    let file = file
        .add(
            "/body/p[2]",
            NewNode::wire("comment")
                .prop(litchi_ops::Key::wire("text"), "a comment")
                .prop(litchi_ops::Key::wire("author"), "Reviewer"),
        )
        .unwrap()
        .file;
    let file = file
        .add(
            "/body",
            NewNode::wire("tbl")
                .prop(litchi_ops::Key::wire("rows"), 2)
                .prop(litchi_ops::Key::wire("cols"), 3),
        )
        .unwrap()
        .file;
    let file = file.add("/body/tbl[1]", NewNode::wire("tr")).unwrap().file;
    let file = file
        .add(
            "/body",
            NewNode::wire("list").prop(litchi_ops::Key::wire("text"), "one\ntwo"),
        )
        .unwrap()
        .file;
    let file = file
        .add(
            "/body/list[1]",
            NewNode::wire("listItem").prop(litchi_ops::Key::wire("text"), "three"),
        )
        .unwrap()
        .file;
    let file = file
        .add(
            "/body",
            NewNode::wire("section").prop(litchi_ops::Key::wire("name"), "Appendix"),
        )
        .unwrap()
        .file;
    let file = reopen(&file);
    assert_eq!(text(&file, "/body/h[1]"), "Title");
    assert_eq!(prop(&file, "/body/h[1]", "level").as_deref(), Some("2"));
    assert_eq!(text(&file, "/body/p[2]/r[2]"), " bold tail");
    assert_eq!(
        prop(&file, "/body/p[2]/r[2]", "bold").as_deref(),
        Some("true")
    );
    assert_eq!(
        prop(&file, "/body/p[2]/hyperlink[1]", "url").as_deref(),
        Some("https://example.org/")
    );
    assert_eq!(
        prop(&file, "/body/p[2]/bookmark[@name=mark]", "name").as_deref(),
        Some("mark")
    );
    assert_eq!(text(&file, "/body/p[2]/footnote[1]"), "a note");
    assert_eq!(
        prop(&file, "/body/p[2]/comment[1]", "author").as_deref(),
        Some("Reviewer")
    );
    assert_eq!(file.query("/body/tbl[1]/tr").unwrap().count(), 3);
    assert_eq!(file.query("/body/tbl[1]/tr[3]/tc").unwrap().count(), 3);
    assert_eq!(file.query("/body/list[1]/listItem").unwrap().count(), 3);
    assert_eq!(
        prop(&file, "/body/section[1]", "name").as_deref(),
        Some("Appendix")
    );
}

#[test]
fn remove_move_and_swap() {
    let file = litchi_ops::create(FileFormat::Odt).unwrap();
    let mut file = file;
    for text in ["a", "b", "c", "d"] {
        file = file
            .add(
                "/body",
                NewNode::wire("p").prop(litchi_ops::Key::wire("text"), text),
            )
            .unwrap()
            .file;
    }
    let moved = file
        .move_to("/body/p[1]", Placement::after("/body/p[3]").unwrap())
        .unwrap();
    let order = |file: &File| -> Vec<String> {
        file.query("/body/p")
            .unwrap()
            .map(|node| node.unwrap().view().text().unwrap().unwrap().into_owned())
            .collect()
    };
    assert_eq!(order(&moved), ["b", "c", "a", "d"]);
    let swapped = moved.swap("/body/p[1]", "/body/p[4]").unwrap();
    assert_eq!(order(&swapped), ["d", "c", "a", "b"]);
    let removed = swapped.remove("/body/p[2]").unwrap();
    assert_eq!(order(&removed), ["d", "a", "b"]);
    let start = removed.move_to("/body/p[3]", Placement::Start).unwrap();
    assert_eq!(order(&start), ["b", "d", "a"]);
    // Cells keep the table grid.
    let table = start
        .add(
            "/body",
            NewNode::wire("tbl")
                .prop(litchi_ops::Key::wire("rows"), 1)
                .prop(litchi_ops::Key::wire("cols"), 2),
        )
        .unwrap()
        .file;
    let error = table.remove("/body/tbl[1]/tr[1]/tc[1]").unwrap_err();
    assert_eq!(error.code(), Code::InvalidValue);
}

#[test]
fn metadata_reads_and_writes() {
    let file = open("corpus/writer-paragraph-styles.odt");
    let file = file
        .set(
            "/metadata",
            props! { litchi_ops::Key::wire("title") => "Unified", litchi_ops::Key::wire("author") => "Ada", litchi_ops::Key::wire("keywords") => "a, b" },
        )
        .unwrap();
    let file = reopen(&file);
    assert_eq!(
        prop(&file, "/metadata", "title").as_deref(),
        Some("Unified")
    );
    assert_eq!(prop(&file, "/metadata", "author").as_deref(), Some("Ada"));
    let metadata = file.metadata().unwrap().unwrap();
    assert_eq!(metadata.title.as_deref(), Some("Unified"));
    let error = file
        .set(
            "/metadata",
            props! { litchi_ops::Key::wire("created") => "2020-01-01" },
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedCapability);
    let error = file
        .set(
            "/metadata",
            props! { litchi_ops::Key::wire("nonsense") => "x" },
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
}

#[test]
fn property_errors_are_typed() {
    let file = open("corpus/writer-paragraph-styles.odt");
    let error = file
        .set(
            "/body/p[1]",
            props! { litchi_ops::Key::wire("nonsense") => true },
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    let error = file
        .set(
            "/body/p[1]",
            props! { litchi_ops::Key::wire("style") => "No Such Style" },
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::InvalidValue);
    let error = file
        .set(
            "/body/p[1]/r[1]",
            props! { litchi_ops::Key::wire("style") => "Standard" },
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::InvalidValue);
    let error = file
        .set(
            "/body/p[1]",
            props! { litchi_ops::Key::wire("align") => "sideways" },
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::InvalidValue);
}

#[test]
fn coalesced_batch_commits_once_and_inverts() {
    let file = litchi_ops::create(FileFormat::Odt).unwrap();
    let mut file = file;
    for index in 0..20 {
        file = file
            .add(
                "/body",
                NewNode::wire("p").prop(litchi_ops::Key::wire("text"), format!("p{index}")),
            )
            .unwrap()
            .file;
    }
    let source = file.to_bytes().unwrap();
    let commit = file
        .edit(|tx| {
            for index in 1..=20 {
                let path = format!("/body/p[{index}]");
                tx.set(
                    path.as_str(),
                    props! { litchi_ops::Key::wire("bold") => true },
                )?;
                tx.set(
                    path.as_str(),
                    props! { litchi_ops::Key::wire("text") => format!("q{index}") },
                )?;
            }
            tx.set(
                "/metadata",
                props! { litchi_ops::Key::wire("title") => "batched" },
            )?;
            Ok(())
        })
        .unwrap();
    assert!(commit.diagnostics().changed());
    let edited = reopen(commit.file());
    assert_eq!(text(&edited, "/body/p[7]"), "q7");
    assert_eq!(prop(&edited, "/body/p[7]", "bold").as_deref(), Some("true"));
    let restored = commit.patch().inverse().apply(commit.file()).unwrap();
    assert_eq!(restored.to_bytes().unwrap(), source);
}

#[test]
fn batch_runs_split_at_replaced_content() {
    let file = open("corpus/writer-paragraph-styles.odt");
    let commit = file
        .edit(|tx| {
            tx.set(
                "/body/p[1]",
                props! { litchi_ops::Key::wire("text") => "one run" },
            )?;
            // The run is inside the paragraph replaced above: the batch
            // resolves it against the result.
            tx.set(
                "/body/p[1]/r[1]",
                props! { litchi_ops::Key::wire("italic") => true },
            )?;
            Ok(())
        })
        .unwrap();
    let file = reopen(commit.file());
    assert_eq!(text(&file, "/body/p[1]/r[1]"), "one run");
    assert_eq!(
        prop(&file, "/body/p[1]/r[1]", "italic").as_deref(),
        Some("true")
    );
}

#[test]
fn create_with_metadata_and_save_atomically() {
    let metadata = litchi_core::Metadata {
        title: Some("Fresh".to_owned()),
        ..litchi_core::Metadata::default()
    };
    let file = litchi_ops::create_with(
        FileFormat::Odt,
        &litchi_ops::CreateOptions::new().metadata(metadata),
    )
    .unwrap();
    let file = file
        .add(
            "/body",
            NewNode::wire("p").prop(litchi_ops::Key::wire("text"), "saved"),
        )
        .unwrap()
        .file;
    let directory = tempfile::tempdir().unwrap();
    let path = directory.path().join("out.odt");
    file.save_as(&path).unwrap();
    let reopened = litchi_ops::open(&path).unwrap();
    assert_eq!(text(&reopened, "/body/p[1]"), "saved");
    assert_eq!(
        reopened.metadata().unwrap().unwrap().title.as_deref(),
        Some("Fresh")
    );
    // The path-opened handle edits and saves back to its origin.
    let edited = reopened
        .set(
            "/body/p[1]",
            props! { litchi_ops::Key::wire("text") => "again" },
        )
        .unwrap();
    edited.save().unwrap();
    let again = litchi_ops::open(&path).unwrap();
    assert_eq!(text(&again, "/body/p[1]"), "again");
    let refused = again.save_with(
        litchi_ops::SaveTo::Path(&path),
        &litchi_ops::SaveOptions::new().overwrite(litchi_ops::Overwrite::Refuse),
    );
    assert!(refused.is_err());
}

#[test]
fn capabilities_report_the_write_surface() {
    use litchi_ops::capabilities::{Capabilities, Verb};
    let capabilities = Capabilities::of(FileFormat::Odt);
    for verb in [
        Verb::Get,
        Verb::Query,
        Verb::Set,
        Verb::Add,
        Verb::Remove,
        Verb::Move,
        Verb::Swap,
        Verb::Edit,
        Verb::Batch,
        Verb::Save,
        Verb::Create,
    ] {
        assert!(capabilities.verb(verb).is_supported(), "{verb:?}");
    }
    let paragraph = capabilities
        .element(litchi_ops::ElementKind::Paragraph)
        .unwrap();
    assert!(
        paragraph
            .property(litchi_ops::Key::wire("text"))
            .unwrap()
            .set()
    );
}

#[test]
fn an_eagerly_opened_path_handle_saves_back_to_its_origin() {
    use litchi_ops::{OpenOptions, SourceMode};
    let file = litchi_ops::create(FileFormat::Odt).unwrap();
    let file = file
        .add(
            "/body",
            NewNode::wire("p").prop(litchi_ops::Key::wire("text"), "saved"),
        )
        .unwrap()
        .file;
    let directory = tempfile::tempdir().unwrap();
    let path = directory.path().join("out.odt");
    file.save_as(&path).unwrap();
    let options = OpenOptions::new().source_mode(SourceMode::Eager);
    let reopened = litchi_ops::open_with(&path, &options).unwrap();
    let edited = reopened
        .set(
            "/body/p[1]",
            props! { litchi_ops::Key::wire("text") => "again" },
        )
        .unwrap();
    edited.save().unwrap();
    let again = litchi_ops::open_with(&path, &options).unwrap();
    assert_eq!(text(&again, "/body/p[1]"), "again");
}

fn unicode_document(packaged: bool, signature: &str, initial: &str) -> Vec<u8> {
    use soapberry_zip::office::{StreamingArchiveLimits, StreamingArchiveWriter};

    let mime = "application/vnd.oasis.opendocument.text";
    let root = if packaged {
        "document-content"
    } else {
        "document"
    };
    let attr = if packaged {
        String::new()
    } else {
        format!(r#" office:mimetype="{mime}""#)
    };
    let xml = format!(
        r#"{signature}<?xml version="1.0"?><office:{root} xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" office:version="1.3"{attr}><office:body><office:text><text:p>{initial}North<text:s text:c="3"/>Star🙂</text:p><text:p>初夏é🙂</text:p><text:p>😂後</text:p></office:text></office:body></office:{root}>"#
    );
    if !packaged {
        return xml.into_bytes();
    }
    let mut archive = StreamingArchiveWriter::new(StreamingArchiveLimits::default());
    archive.write_stored("mimetype", mime.as_bytes()).unwrap();
    archive.write_stored("content.xml", xml.as_bytes()).unwrap();
    let manifest = format!(
        r#"<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3"><manifest:file-entry manifest:full-path="/" manifest:media-type="{mime}"/><manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/></manifest:manifest>"#
    );
    archive
        .write_stored("META-INF/manifest.xml", manifest.as_bytes())
        .unwrap();
    archive.finish_to_bytes().unwrap()
}

#[test]
fn paragraph_and_run_queries_distinguish_a_signature_from_a_content_character() {
    for packaged in [true, false] {
        for signature in ["", "\u{feff}"] {
            for initial in ["\u{feff}", "&#xFEFF;"] {
                let bytes = unicode_document(packaged, signature, initial);
                let file = open_bytes(bytes.clone()).unwrap();
                assert_eq!(file.to_bytes().unwrap(), bytes);
                let expected = "\u{feff}North   Star🙂";
                assert_eq!(file.text().unwrap(), format!("{expected}\n初夏é🙂\n😂後"));
                for selector in ["p", "r"] {
                    let node = file.query(selector).unwrap().next().unwrap().unwrap();
                    assert_eq!(node.view().text().unwrap().as_deref(), Some(expected));
                }
                let updated = file
                    .set(
                        "/body/p[2]",
                        props! {litchi_ops::Key::wire("text")=>"漢 & 🙂"},
                    )
                    .unwrap();
                let reopened = open_bytes(updated.to_bytes().unwrap()).unwrap();
                assert_eq!(
                    reopened.text().unwrap(),
                    format!("{expected}\n漢 & 🙂\n😂後")
                );
            }
        }
    }
}

#[cfg(all(feature = "conversion", feature = "docx", feature = "markdown"))]
#[test]
fn byte_order_mark_does_not_change_markdown_or_docx_conversion() {
    use litchi_ops::markdown::ToMarkdown;

    for packaged in [true, false] {
        let render = |signature| {
            let file = open_bytes(unicode_document(packaged, signature, "\u{feff}")).unwrap();
            let markdown = file.to_markdown().unwrap();
            let docx = file.convert_to(FileFormat::Docx).unwrap().output;
            let exported = open_bytes(docx).unwrap().text().unwrap();
            assert!(exported.contains("Star🙂"));
            (markdown, exported)
        };
        assert_eq!(render("\u{feff}"), render(""));
    }
}

#[test]
fn ruby_edits_round_trip_libreoffice_automatic_styles() {
    use litchi_ops::{
        Key,
        keys::ruby,
        tokens::ruby::{RubyAlign, RubyPosition},
    };
    let source =
        fixture("../libreoffice-core/writerperfect/qa/unit/data/writer/epubexport/simple-ruby.odt");
    let file = open_bytes(source.clone()).unwrap();
    let path = "/ruby[1]";
    let same = file.set(path, props! {
        Key::wire("base") => "base text", Key::wire("text") => "ruby text",
        Key::wire("style") => "Ru1", Key::wire("rubyPosition") => "above", Key::wire("rubyAlign") => "left",
    }).unwrap();
    assert_eq!(same.to_bytes().unwrap(), source);

    let changed = file
        .set(
            path,
            props! {
                ruby::BASE => "漢  字 & <山>", ruby::TEXT => "かんじ & <やま>",
                ruby::RUBY_POSITION => RubyPosition::Below, ruby::RUBY_ALIGN => RubyAlign::DistributeSpace,
            },
        )
        .unwrap();
    let changed = reopen(&changed);
    assert_eq!(
        prop(&changed, path, "base").as_deref(),
        Some("漢  字 & <山>")
    );
    assert_eq!(text(&changed, path), "かんじ & <やま>");
    let node = changed.get(path).unwrap();
    assert_eq!(
        node.get(ruby::RUBY_POSITION).unwrap(),
        Some(RubyPosition::Below)
    );
    assert_eq!(
        node.get(ruby::RUBY_ALIGN).unwrap(),
        Some(RubyAlign::DistributeSpace)
    );
    assert_eq!(
        changed.query("ruby[rubyPosition=below]").unwrap().count(),
        1
    );
    let restored = changed
        .set(path, props! {Key::wire("style") => "Ru1"})
        .unwrap();
    assert_eq!(
        prop(&reopen(&restored), path, "rubyPosition").as_deref(),
        Some("above")
    );
    assert!(
        file.set(path, props! {Key::wire("rubyPosition") => "left"})
            .is_err()
    );
}

#[test]
fn nested_ruby_keeps_links_and_shared_styles() {
    use litchi_ops::Key;
    let xml = String::from_utf8(fixture("odt/ruby-hyperlink.fodt")).unwrap();
    let second = r#"<text:span><text:a xlink:href="https://example.org/"><text:ruby text:style-name="Ru1"><text:ruby-base>月</text:ruby-base><text:ruby-text>つき</text:ruby-text></text:ruby></text:a></text:span>"#;
    let xml = xml.replace(
        "</text:p>",
        &format!("{second}</text:p><text:p>other</text:p>"),
    );
    let file = open_bytes(xml.as_bytes().to_vec()).unwrap();
    assert_eq!(file.query("ruby").unwrap().count(), 2);
    let changed = file
        .set("/body/p[2]", props! {Key::wire("text") => "new"})
        .unwrap();
    assert_eq!(
        changed.to_bytes().unwrap(),
        xml.replace(">other<", ">new<").as_bytes()
    );
    let changed = file.set("/ruby[1]", props! {
        Key::wire("base") => "一日", Key::wire("textStyle") => "Rubies", Key::wire("rubyPosition") => "below"
    }).unwrap();
    let changed = reopen(&changed);
    let output = String::from_utf8(changed.to_bytes().unwrap()).unwrap();
    let base = xml
        .split_once("<text:ruby-base>")
        .unwrap()
        .1
        .split_once("</text:ruby-base>")
        .unwrap()
        .0;
    assert!(output.contains(base));
    assert!(output.contains(second));
    assert_eq!(
        prop(&changed, "/ruby[1]", "textStyle").as_deref(),
        Some("Rubies")
    );
    assert_eq!(
        prop(&changed, "/ruby[2]", "rubyPosition").as_deref(),
        Some("above")
    );
    let edited = changed
        .set("/ruby[2]", props! {Key::wire("text") => "げつ"})
        .unwrap();
    assert_eq!(text(&reopen(&edited), "/ruby[2]"), "げつ");
    assert!(
        String::from_utf8(edited.to_bytes().unwrap())
            .unwrap()
            .contains(&second.replace("つき", "げつ"))
    );
}

#[test]
fn ruby_is_only_visited_by_explicit_selectors() {
    let xml = String::from_utf8(fixture("odt/ruby-hyperlink.fodt")).unwrap();
    for source in [xml.clone(), xml.replace("ruby-text", "span")] {
        let file = open_bytes(source.into_bytes()).unwrap();
        for selector in ["[type=paragraph]", ":contains(一日)", "/*", "[style=Ru1]"] {
            for node in file.query(selector).unwrap() {
                assert_ne!(node.unwrap().kind(), litchi_ops::ElementKind::Ruby);
            }
        }
        let err = file.get("/header[1]").unwrap_err();
        assert_eq!(err.code(), Code::PathNotFound);
        assert!(!err.to_string().contains("ruby["));
    }
}

fn ruby_doc(common: &str, automatic: &str, ruby: &str) -> File {
    open_bytes(format!(r#"<office:document office:mimetype="application/vnd.oasis.opendocument.text" office:version="1.3"
    xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
    xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0">
    <office:styles>{common}</office:styles><office:automatic-styles>{automatic}</office:automatic-styles>
    <office:body><office:text><text:p>{ruby}</text:p></office:text></office:body></office:document>"#).into_bytes()).unwrap()
}

const RUBY: &str = r#"<text:ruby><text:ruby-base>山</text:ruby-base><text:ruby-text>やま</text:ruby-text></text:ruby>"#;
const RB: &str = r#"<style:style style:name="RB" style:family="text"/>"#;

#[test]
fn ruby_base_replacement_protects_embedded_content() {
    use litchi_ops::keys::ruby::BASE;
    for markup in [
        r#"<text:bookmark-start text:name="mark"/>"#,
        "<text:note><text:note-body><text:p>note</text:p></text:note-body></text:note>",
        "<text:page-number>1</text:page-number>",
        "<office:annotation><text:p>note</text:p></office:annotation>",
        "<text:a>linked</text:a>",
        RUBY,
    ] {
        let xml = RUBY.replace('山', &format!("<text:span>{markup}山</text:span>"));
        let file = ruby_doc("", "", &xml);
        let same = prop(&file, "/ruby[1]", "base").unwrap();
        assert_eq!(
            file.set("/ruby[1]", props! {BASE => same})
                .unwrap()
                .to_bytes()
                .unwrap(),
            file.to_bytes().unwrap()
        );
        assert_eq!(
            file.set("/ruby[1]", props! {BASE => "新"})
                .unwrap_err()
                .code(),
            Code::UnsupportedCapability,
            "{markup}"
        );
    }
    let file = ruby_doc(
        "",
        "",
        &RUBY.replace(
            '山',
            "<text:span>山<text:s/><text:tab/><text:line-break/></text:span>",
        ),
    );
    let edited = file.set("/ruby[1]", props! {BASE => "新"}).unwrap();
    assert_eq!(
        prop(&reopen(&edited), "/ruby[1]", "base").as_deref(),
        Some("新")
    );
}

#[test]
fn ruby_rejects_unreadable_encodings() {
    let file = ruby_doc("", "", RUBY);
    assert_eq!(
        file.set(
            "/ruby[1]",
            props! {litchi_ops::keys::ruby::TEXT => " ".repeat(1_000_001)}
        )
        .unwrap_err()
        .code(),
        Code::InvalidValue
    );
    for value in [
        " ".repeat(1_000_001),
        "&".repeat(850_000),
        "\t".repeat(390_000),
    ] {
        assert_eq!(
            file.set("/ruby[1]", props! {litchi_ops::keys::ruby::BASE => value})
                .unwrap_err()
                .code(),
            Code::InvalidValue
        );
    }
}

#[test]
fn ruby_reading_whitespace_and_lexical_content_survive() {
    use litchi_ops::keys::ruby::{TEXT, TEXT_STYLE};
    let file = ruby_doc(RB, "", &RUBY.replace("やま", "&#32;&#9;<!--keep-->&#32;"));
    let styled = file.set("/ruby[1]", props! {TEXT_STYLE => "RB"}).unwrap();
    let xml = String::from_utf8(styled.to_bytes().unwrap()).unwrap();
    assert!(xml.contains(
        r#"<text:ruby-text text:style-name="RB">&#32;&#9;<!--keep-->&#32;</text:ruby-text>"#
    ));
    for reading in ["  ", "\t", "\n", " \t\r\n "] {
        let edited = styled.set("/ruby[1]", props! {TEXT => reading}).unwrap();
        assert_eq!(text(&reopen(&edited), "/ruby[1]"), reading);
    }
}

#[test]
fn ruby_style_uses_the_local_text_namespace() {
    use litchi_ops::{Key, keys::ruby::TEXT_STYLE};
    let style = r#"<style:style style:name="Ru" style:family="ruby"/>"#;
    for attr in ["", r#"t:style-name="Ru""#] {
        let input = format!(
            r#"<ruby xmlns="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:text="urn:other" xmlns:t="urn:oasis:names:tc:opendocument:xmlns:text:1.0" {attr}><ruby-base>山</ruby-base><ruby-text>やま</ruby-text></ruby>"#
        );
        let file = ruby_doc(RB, style, &input);
        let edited = file
            .set(
                "/ruby[1]",
                props! {Key::wire("rubyPosition") => "below", TEXT_STYLE => "RB"},
            )
            .unwrap();
        let reopened = reopen(&edited);
        assert_eq!(
            prop(&reopened, "/ruby[1]", "rubyPosition").as_deref(),
            Some("below")
        );
        assert_eq!(
            prop(&reopened, "/ruby[1]", "textStyle").as_deref(),
            Some("RB")
        );
    }
}

const STYLED_RUBY: &str = r#"<text:ruby text:style-name="Ru"><text:ruby-base>山</text:ruby-base><text:ruby-text>やま</text:ruby-text></text:ruby>"#;

#[test]
fn ruby_position_reads_libreoffice_extensions_and_preserves_opaque_styles() {
    use litchi_ops::Key;
    for attrs in [
        r#"style:ruby-position="above" loext:ruby-position="above""#,
        r#"loext:ruby-position="above""#,
        r#"loext:ruby-position="above" style:ruby-position="below""#,
    ] {
        let styles = format!(
            r#"<style:style style:name="Ru" style:family="ruby"><style:ruby-properties {attrs}/></style:style>
        <style:style style:name="Unused" style:family="ruby"><style:ruby-properties loext:unknown="value"/></style:style>"#
        );
        let file = ruby_doc("", &styles, STYLED_RUBY);
        assert_eq!(file.query("ruby[rubyPosition=above]").unwrap().count(), 1);
        let edited = file
            .set("/ruby[1]", props! {Key::wire("rubyPosition") => "below"})
            .unwrap();
        assert_eq!(
            prop(&reopen(&edited), "/ruby[1]", "rubyPosition").as_deref(),
            Some("below")
        );
        assert!(
            String::from_utf8(edited.to_bytes().unwrap())
                .unwrap()
                .contains(attrs)
        );
    }
    let opaque = r#"<style:style style:name="Ru" style:family="ruby"><style:ruby-properties style:ruby-align="left" loext:unknown="value"/></style:style>"#;
    let file = ruby_doc("", opaque, STYLED_RUBY);
    assert_eq!(
        prop(&file, "/ruby[1]", "rubyAlign").as_deref(),
        Some("left")
    );
    assert_eq!(
        file.set("/ruby[1]", props! {Key::wire("rubyAlign") => "right"})
            .unwrap_err()
            .code(),
        Code::UnsupportedCapability
    );
    let edited = file
        .set("/ruby[1]", props! {Key::wire("text") => "さん"})
        .unwrap();
    assert!(
        String::from_utf8(edited.to_bytes().unwrap())
            .unwrap()
            .contains(opaque)
    );
}

#[test]
fn ruby_properties_inherit_from_common_and_default_styles() {
    use litchi_ops::Key;
    let common = r#"<style:default-style style:family="ruby"><style:ruby-properties style:ruby-position="below" style:ruby-align="left"/></style:default-style>
    <style:style style:name="Ru" style:family="ruby"><style:ruby-properties style:ruby-position="above"/></style:style>"#;
    let automatic =
        r#"<style:style style:name="Ru" style:family="ruby" style:parent-style-name="Ru"/>"#;
    let file = ruby_doc(common, automatic, &format!("{RUBY}{STYLED_RUBY}"));
    for (path, position) in [("/ruby[1]", "below"), ("/ruby[2]", "above")] {
        assert_eq!(prop(&file, path, "rubyPosition").as_deref(), Some(position));
        assert_eq!(prop(&file, path, "rubyAlign").as_deref(), Some("left"));
        let same = file
            .set(
                path,
                props! {Key::wire("rubyPosition") => position, Key::wire("rubyAlign") => "left"},
            )
            .unwrap();
        assert_eq!(same.to_bytes().unwrap(), file.to_bytes().unwrap());
    }
    let edited = file
        .set("/ruby[2]", props! {Key::wire("rubyAlign") => "center"})
        .unwrap();
    assert_eq!(
        prop(&reopen(&edited), "/ruby[2]", "rubyPosition").as_deref(),
        Some("above")
    );
}

#[test]
fn ruby_character_styles_are_resolved_by_family() {
    let paragraph = r#"<style:style style:name="RB" style:family="paragraph"/>"#;
    for file in [
        ruby_doc(RB, paragraph, RUBY),
        ruby_doc(&format!("{paragraph}{RB}"), "", RUBY),
    ] {
        let edited = file
            .set(
                "/ruby[1]",
                props! {litchi_ops::keys::ruby::TEXT_STYLE => "RB"},
            )
            .unwrap();
        assert_eq!(
            prop(&reopen(&edited), "/ruby[1]", "textStyle").as_deref(),
            Some("RB")
        );
    }
}

#[test]
fn common_style_edits_keep_automatic_overrides_and_family_identity() {
    use litchi_ops::Key;
    let automatic = r#"<office:automatic-styles><s:style s:name="A" s:family="paragraph" s:parent-style-name="Child"><s:text-properties f:font-style="normal"/></s:style></office:automatic-styles>"#;
    let source = format!(r#"<office:document office:mimetype="application/vnd.oasis.opendocument.text" office:version="1.3"
    xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
    xmlns:s="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:f="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0">
    <office:styles><s:style s:name="Heading_20_1" s:display-name="Heading 1" s:family="paragraph"><s:text-properties f:font-weight='bold'/></s:style>
    <s:style s:name="Child" s:family="paragraph" s:parent-style-name="Heading_20_1"/>
    <s:style s:name="Child" s:family="text"/></office:styles>{automatic}
    <office:body><office:text><text:p text:style-name="A"><text:span text:style-name="Child">sample</text:span></text:p></office:text></office:body></office:document>"#).into_bytes();
    let file = open_bytes(source.clone()).unwrap();
    assert_eq!(
        prop(&file, "/styles/Heading 1", "id").as_deref(),
        Some("Heading_20_1")
    );
    let heading = "/styles/Heading_20_1";
    let same = file
        .set(heading, props! {Key::wire("bold") => true})
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), source);
    let edit = file
        .edit(|tx| {
            tx.set(
                heading,
                props! {Key::wire("italic") => true, Key::wire("align") => "center", Key::wire("size") => "16pt"},
            )?;
            tx.set("/styles/character:Child", props! {Key::wire("italic") => true})?;
            Ok(())
        })
        .unwrap();
    let edited = reopen(edit.file());
    assert!(
        String::from_utf8(edited.to_bytes().unwrap())
            .unwrap()
            .contains(automatic)
    );
    assert_eq!(
        prop(&edited, "/body/p[1]", "align").as_deref(),
        Some("center")
    );
    assert_eq!(
        prop(&edited, "/body/p[1]", "italic").as_deref(),
        Some("false")
    );
    assert_eq!(
        prop(&edited, "/body/p[1]/r[1]", "italic").as_deref(),
        Some("true")
    );
    assert!(
        edited
            .set(heading, props! {Key::wire("basedOn") => "Child"})
            .is_err()
    );
    for path in [
        heading,
        "/styles/paragraph:Child",
        "/styles/character:Child",
    ] {
        assert!(edited.remove(path).is_err(), "{path}");
    }
    assert_eq!(
        edit.patch()
            .inverse()
            .apply(edit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        source
    );
}

#[test]
fn packaged_style_creation_references_and_removal() {
    use litchi_ops::Key;
    let file = litchi_ops::create(FileFormat::Odt).unwrap();
    let base = file
        .add(
            "/styles",
            NewNode::wire("style").prop(Key::wire("name"), "My Base"),
        )
        .unwrap();
    let new = base
        .file
        .add(
            "/styles",
            NewNode::wire("style")
                .prop(Key::wire("id"), "Child")
                .prop(Key::wire("basedOn"), "My Base")
                .prop(Key::wire("next"), "My Base")
                .prop(Key::wire("lineSpacing"), "1.5x")
                .prop(Key::wire("keepNext"), true)
                .prop(Key::wire("color"), "#123456")
                .prop(Key::wire("font.latin"), "Liberation Serif"),
        )
        .unwrap();
    let path = new.path.to_string();
    let unchanged = litchi_odf_common::package::raw_identical_members(
        &base.file.to_bytes().unwrap(),
        &new.file.to_bytes().unwrap(),
    )
    .unwrap();
    assert!(unchanged.contains("content.xml") && unchanged.contains("META-INF/manifest.xml"));
    let file = reopen(&new.file);
    assert_eq!(prop(&file, &path, "basedOn").as_deref(), Some("My_20_Base"));
    assert_eq!(prop(&file, &path, "keepNext").as_deref(), Some("true"));
    assert_eq!(prop(&file, &path, "lineSpacing").as_deref(), Some("150%"));
    assert!(file.remove("/styles/My_20_Base").is_err());
    assert!(
        file.set(
            &path,
            props! {Key::wire("name") => "Updated", Key::wire("qFormat") => true}
        )
        .is_err()
    );
    let file = file
        .set(&path, props! {Key::wire("name") => "Updated"})
        .unwrap();
    assert_eq!(
        prop(&file, "/styles/Updated", "id").as_deref(),
        Some("Child")
    );
    assert!(file.remove("/styles/Updated").unwrap().get(&path).is_err());
}

#[test]
fn character_style_sharing_a_paragraph_id_replays_as_run_formatting() {
    use litchi_ops::{BatchMode, Key};
    let file = ruby_doc(
        r#"<style:style style:name="Base" style:family="paragraph"/>"#,
        "",
        "text",
    );
    let added = file
        .add(
            "/styles",
            NewNode::wire("style")
                .prop(Key::wire("id"), "Base")
                .prop(Key::wire("name"), "My character")
                .prop(Key::wire("type"), "character")
                .prop(Key::wire("bold"), true),
        )
        .unwrap();
    assert_eq!(added.path.to_string(), "/styles/character:Base");
    let file = reopen(&added.file);
    assert!(
        file.set(&added.path, props! {Key::wire("align")=>"center"})
            .is_err()
    );
    let path = "/body/p[1]/r[1]";
    let file = file
        .set(path, props! {Key::wire("style")=>"My character"})
        .unwrap();
    assert_eq!(prop(&file, path, "bold").as_deref(), Some("true"));
    let dump = file.dump().unwrap();
    let blank = litchi_ops::create(FileFormat::Odt).unwrap();
    let replay = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
    assert_eq!(prop(replay.file(), path, "bold").as_deref(), Some("true"));
}

#[test]
fn first_flat_style_add_preserves_the_original_body_and_undo() {
    use litchi_ops::Key;
    let source = fixture("odt/frame-content.fodt");
    let file = open_bytes(source.clone()).unwrap();
    let edit = file
        .edit(|tx| {
            tx.add(
                "/styles",
                NewNode::wire("style")
                    .prop(Key::wire("name"), "First")
                    .prop(Key::wire("align"), "center"),
            )?;
            Ok(())
        })
        .unwrap();
    let updated = reopen(edit.file());
    assert_eq!(
        prop(&updated, "/styles/First", "align").as_deref(),
        Some("center")
    );
    let xml = String::from_utf8(updated.to_bytes().unwrap()).unwrap();
    let before = String::from_utf8(source.clone()).unwrap();
    assert_eq!(
        xml.split_once("<office:body>").unwrap().1,
        before.split_once("<office:body>").unwrap().1
    );
    assert_eq!(
        edit.patch()
            .inverse()
            .apply(edit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        source
    );
}
