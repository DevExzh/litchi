//! Dumps of binary Word documents with headers, footers, fields, links,
//! notes, breaks and contents tables, and their replay.
#![cfg(feature = "doc")]
#![allow(clippy::unwrap_used, reason = "fixed fixtures")]
use litchi_core::FileFormat;
use litchi_ops::{BatchMode, File, Key, NewNode, batch, create, open_bytes};

fn run(file: &File, json: &str) -> File {
    let commands = batch::from_bytes(json.as_bytes(), &batch::SourceLimits::default()).unwrap();
    let result = file.batch(&commands, BatchMode::Atomic).unwrap();
    open_bytes(result.file().to_bytes().unwrap()).unwrap()
}

fn items(file: &File) -> (Vec<String>, Vec<String>) {
    let dump = file.dump().unwrap();
    (
        dump.items()
            .iter()
            .map(|item| serde_json::to_string(item).unwrap())
            .collect(),
        dump.warnings().iter().map(ToString::to_string).collect(),
    )
}

fn replay(file: &File) -> File {
    let dump = file.dump().unwrap();
    let result = create(FileFormat::Doc)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap_or_else(|e| panic!("{e}: {:?}", e.item().map(|i| &dump.items()[i])));
    open_bytes(result.file().to_bytes().unwrap()).unwrap()
}

/// Paths and texts of every node of `kind`.
fn texts(file: &File, kind: &str) -> Vec<(String, String)> {
    file.query(kind)
        .unwrap()
        .map(|node| {
            let node = node.unwrap();
            (
                node.path().to_string(),
                node.view().text().unwrap().unwrap_or_default().into_owned(),
            )
        })
        .collect()
}

const RICH: &str = r#"[
    {"command":"add","parent":"/styles","type":"style","props":{"id":"Heading1","name":"heading 1","type":"paragraph"}},
    {"command":"add","parent":"/body","type":"p","props":{"text":"Title","style":"Heading1"}},
    {"command":"add","parent":"/body","type":"p","props":{"text":"Page "}},
    {"command":"add","parent":"/body/p[3]","type":"field","props":{"fieldType":"page","fldLock":"true"}},
    {"command":"add","parent":"/body/p[3]","type":"r","props":{"text":" of ","bold":"true"}},
    {"command":"add","parent":"/body/p[3]","type":"field","props":{"instruction":"NUMPAGES","text":"4"}},
    {"command":"add","parent":"/body/p[3]","type":"hyperlink","props":{"url":"https://example.com/","text":"link"}},
    {"command":"add","parent":"/body/p[3]","type":"footnote","props":{"text":"First"}},
    {"command":"add","parent":"/footnote[1]","type":"p","props":{"text":"Second line"}},
    {"command":"set","path":"/footnote[1]/p[2]","props":{"align":"right"}},
    {"command":"add","parent":"/body/p[3]","type":"r","props":{"text":" after"}},
    {"command":"add","parent":"/body/p[3]","type":"endnote","props":{"text":"End"}},
    {"command":"add","parent":"/body","type":"p","props":{"text":"x"}},
    {"command":"add","parent":"/body/p[4]","type":"break","props":{"type":"page"}},
    {"command":"add","parent":"/body/p[4]","type":"r","props":{"text":"y"}},
    {"command":"add","parent":"/body/p[4]","type":"break","props":{"type":"line"}},
    {"command":"add","parent":"/body/p[4]","type":"break","props":{"type":"column"}},
    {"command":"add","parent":"/body","type":"p","props":{"text":"last"}},
    {"command":"add","parent":"/","type":"header","props":{"text":"Head","align":"center"}},
    {"command":"add","parent":"/","type":"header","props":{"type":"first","text":"One"}},
    {"command":"add","parent":"/","type":"footer","props":{"type":"even","text":"- "}},
    {"command":"add","parent":"/footer[1]/p[1]","type":"field","props":{"fieldType":"page"}},
    {"command":"add","parent":"/footer[1]/p[1]","type":"r","props":{"text":" -"}}]"#;

#[test]
fn marks_replay_to_the_same_document() {
    let file = run(&create(FileFormat::Doc).unwrap(), RICH);
    let (first, warnings) = items(&file);
    assert_eq!(warnings, Vec::<String>::new());
    let copy = replay(&file);
    assert_eq!(items(&copy).0, first);
    for kind in [
        "p",
        "r",
        "header",
        "footer",
        "footnote",
        "endnote",
        "field",
        "hyperlink",
        "break",
    ] {
        assert_eq!(texts(&copy, kind), texts(&file, kind), "{kind}");
    }
}

/// A source can store headers for first and even pages that it does not show.
#[test]
fn unused_headers_stay_unused() {
    let file = run(
        &create(FileFormat::Doc).unwrap(),
        r#"[
        {"command":"add","parent":"/","type":"header","props":{"type":"first","text":"One"}},
        {"command":"add","parent":"/","type":"header","props":{"type":"even","text":"Two"}},
        {"command":"set","path":"/section[1]","props":{"titlePage":"false"}},
        {"command":"set","path":"/","props":{"evenAndOddHeaders":"false"}}]"#,
    );
    let copy = replay(&file);
    assert_eq!(items(&copy).0, items(&file).0);
    assert_eq!(texts(&copy, "header").len(), 2);
    let switch = |file: &File, path: &str, key: &str| {
        let node = file.get(path).unwrap();
        node.view()
            .format()
            .unwrap()
            .any(|p| p.key() == key && p.to_string() == "true")
    };
    for file in [&file, &copy] {
        assert!(!switch(file, "/", "evenAndOddHeaders"));
        assert!(!switch(file, "/section[1]", "titlePage"));
    }
}

/// The entries of a contents table are pages of the application that made
/// it. The replay has the table and names its paragraphs' loss once.
#[test]
fn contents_tables_replay_as_their_field() {
    let file = run(
        &create(FileFormat::Doc).unwrap(),
        r#"[
        {"command":"add","parent":"/styles","type":"style","props":{"id":"Heading1","name":"heading 1","type":"paragraph"}},
        {"command":"add","parent":"/body","type":"p","props":{"text":"One","style":"Heading1"}},
        {"command":"add","parent":"/body","type":"p","props":{"text":"Two","style":"Heading1"}},
        {"command":"add","parent":"/body","type":"toc","props":{"levels":"1-2"},"index":1},
        {"command":"add","parent":"/body","type":"p","props":{"text":"end"}}]"#,
    );
    let (_, warnings) = items(&file);
    assert_eq!(warnings.len(), 1, "{warnings:?}");
    let copy = replay(&file);
    assert_eq!(texts(&copy, "toc").len(), 1);
    let field = |file: &File| texts(file, "field")[0].0.clone();
    assert_eq!(field(&copy), field(&file));
    let body = |file: &File| {
        let mut all: Vec<String> = texts(file, "p").into_iter().map(|(_, text)| text).collect();
        all.retain(|text| ["One", "Two", "end"].contains(&text.as_str()));
        all
    };
    assert_eq!(body(&copy), body(&file));
}

/// Files that Word and LibreOffice wrote, with sections, notes with tables,
/// fields in footers and page breaks before formatted text.
#[test]
fn fixtures_with_marks_replay() {
    for (name, kinds) in [
        ("first-header-footer.doc", &["footnote"][..]),
        ("FancyFoot.doc", &["footer"]),
        ("3endnotes.doc", &["header", "footer", "endnote"]),
        ("tdf71749_with_footnote.doc", &[]),
        ("watermark.doc", &[]),
        ("HeaderFooterUnicode.doc", &["header", "footer"]),
    ] {
        let path = format!(
            "{}/../../test-data/ole/doc/{name}",
            env!("CARGO_MANIFEST_DIR")
        );
        let Ok(bytes) = std::fs::read(&path) else {
            panic!("{path}");
        };
        let file = open_bytes(bytes).unwrap();
        let copy = replay(&file);
        for kind in kinds {
            assert_eq!(
                texts(&copy, kind).len(),
                texts(&file, kind).len(),
                "{name} {kind}"
            );
        }
        for lost in ["DOC fields", "DOC notes", "headers and footers", "pictures"] {
            let (_, warnings) = items(&file);
            let count = warnings.iter().filter(|text| text.contains(lost)).count();
            assert!(count <= 2, "{name}: {count} warnings about {lost}");
        }
    }
}

/// More marks than one replay takes are left out as a whole.
#[test]
fn marks_beyond_the_limits_are_left_out() {
    let header = NewNode::wire("header").prop(Key::wire("text"), vec!["a"; 5_100].join("\n"));
    let file = run(
        &create(FileFormat::Doc)
            .unwrap()
            .add("/", header)
            .unwrap()
            .file,
        r#"[{"command":"add","parent":"/body","type":"p","props":{"text":"x"}},
        {"command":"add","parent":"/body/p[2]","type":"field","props":{"fieldType":"page"}}]"#,
    );
    let (_, warnings) = items(&file);
    assert_eq!(warnings.len(), 1, "{warnings:?}");
    let copy = replay(&file);
    assert_eq!(texts(&copy, "header").len(), 0);
    assert_eq!(texts(&copy, "p")[1].1, "x1");
}

/// Text that switches off the formatting before it is one command.
#[test]
fn a_run_is_not_split_into_characters() {
    let path = format!(
        "{}/../../test-data/govdocs1/doc/522584.doc",
        env!("CARGO_MANIFEST_DIR")
    );
    let file = open_bytes(std::fs::read(path).unwrap()).unwrap();
    let (items, _) = items(&file);
    let runs = items.iter().filter(|item| item.contains(r#""type":"r"#));
    assert!((1..10).contains(&runs.count()));
}

/// A thousand marks in one paragraph keep the file small, and their dump
/// replays.
#[test]
fn a_thousand_marks_do_not_repeat_the_tables() {
    let commands: Vec<String> = (0..1_000)
        .map(|i| {
            let (kind, props) = match i % 4 {
                0 => ("r", format!(r#""text":"{i} ","bold":"{}""#, i % 8 == 0)),
                1 => ("field", r#""fieldType":"page""#.to_owned()),
                2 => ("footnote", format!(r#""text":"n{i}""#)),
                _ => ("break", r#""type":"line""#.to_owned()),
            };
            format!(
                r#"{{"command":"add","parent":"/body/p[1]","type":"{kind}","props":{{{props}}}}}"#
            )
        })
        .collect();
    let file = run(
        &create(FileFormat::Doc).unwrap(),
        &format!("[{}]", commands.join(",")),
    );
    assert!(file.to_bytes().unwrap().len() < 160_000);
    assert_eq!(texts(&file, "footnote").len(), 250);
    let copy = replay(&file);
    assert_eq!(items(&copy).0, items(&file).0);
}
