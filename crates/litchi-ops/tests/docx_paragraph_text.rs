//! Character formatting of whole DOCX paragraphs: `set` changes all runs,
//! and `get` reports what all runs have in common.
#![cfg(feature = "docx")]

use litchi_core::FileFormat;
use litchi_ops::batch::{BatchItem, SourceLimits};
use litchi_ops::{BatchMode, Code, File, Key, PropValue, Props};

/// Each key with two values.
const KEYS: [(&str, &str, &str); 12] = [
    ("font.latin", "Arial", "Calibri"),
    ("font.ea", "SimSun", "MS Mincho"),
    ("font.cs", "Tahoma", "David"),
    ("font.asciiTheme", "minorHAnsi", "majorHAnsi"),
    ("font.hAnsiTheme", "minorHAnsi", "majorHAnsi"),
    ("font.eaTheme", "minorEastAsia", "majorEastAsia"),
    ("font.csTheme", "minorBidi", "majorBidi"),
    ("size.cs", "14pt", "10.5pt"),
    ("bold.cs", "true", "false"),
    ("italic.cs", "true", "false"),
    ("underline.color", "#FF0000", "#00B050"),
    ("rStyle", "Strong", "Emphasis"),
];

fn batch(file: &File, json: &str) -> File {
    let items: Vec<BatchItem<'_>> =
        litchi_ops::batch::from_bytes(json.as_bytes(), &SourceLimits::default()).unwrap();
    file.batch(&items, BatchMode::Atomic)
        .unwrap_or_else(|error| panic!("{json}: {error}"))
        .file()
        .clone()
}

/// A paragraph of two runs, the second one bold, and a neighbour.
fn document() -> File {
    batch(
        &litchi_ops::create(FileFormat::Docx).unwrap(),
        r#"[
        {"command":"add","parent":"/body","type":"paragraph"},
        {"command":"add","parent":"/body/p[1]","type":"run","props":{"text":"one"}},
        {"command":"add","parent":"/body/p[1]","type":"run","props":{"text":"two","bold":true,"underline":"double"}},
        {"command":"add","parent":"/body","type":"paragraph","props":{"text":"next"}}
        ]"#,
    )
}

fn set(file: &File, path: &str, key: &'static str, value: Option<&'static str>) -> File {
    let value = value.map_or(PropValue::Null, PropValue::from);
    let props = Props::new().with(Key::wire(key), value);
    file.set(path, props)
        .unwrap_or_else(|error| panic!("{path} {key}: {error}"))
}

fn get(file: &File, path: &str, key: &str) -> Option<String> {
    let node = file.get(path).unwrap();
    let view = node.view();
    let mut format = view.format().unwrap();
    format
        .find(|property| property.key() == key)
        .map(|property| property.to_string())
}

fn xml(file: &File) -> Vec<u8> {
    file.to_bytes().unwrap()
}

#[test]
fn a_key_formats_all_runs_and_reads_back() {
    let file = document();
    for (key, first, second) in KEYS {
        assert_eq!(get(&file, "/body/p[1]", key), None, "{key}");
        let one = set(&file, "/body/p[1]", key, Some(first));
        assert_eq!(get(&one, "/body/p[1]", key).as_deref(), Some(first));
        for run in [1, 2] {
            let run = format!("/body/p[1]/r[{run}]");
            assert_eq!(get(&one, &run, key).as_deref(), Some(first), "{key}");
        }
        // The neighbour and the other formatting stay.
        assert_eq!(get(&one, "/body/p[2]", key), None, "{key}");
        assert_eq!(
            get(&one, "/body/p[1]/r[2]", "bold").as_deref(),
            Some("true")
        );
        assert_eq!(
            get(&one, "/body/p[1]/r[2]", "underline").as_deref(),
            Some("double")
        );
        // The reported value changes nothing.
        let again = set(&one, "/body/p[1]", key, Some(first));
        assert_eq!(xml(&again), xml(&one), "{key}");
        // One run that differs: the paragraph has no value.
        let mixed = set(&one, "/body/p[1]/r[2]", key, Some(second));
        assert_eq!(get(&mixed, "/body/p[1]", key), None, "{key}");
        let two = set(&mixed, "/body/p[1]", key, Some(second));
        assert_eq!(get(&two, "/body/p[1]", key).as_deref(), Some(second));
        let none = set(&two, "/body/p[1]", key, None);
        assert_eq!(get(&none, "/body/p[1]", key), None, "{key}");
        assert_eq!(get(&none, "/body/p[1]/r[1]", key), None, "{key}");
    }
}

#[test]
fn a_batch_can_change_a_key_and_change_it_back() {
    for (key, first, second) in KEYS {
        let start = set(&document(), "/body/p[1]", key, Some(first));
        let item = |value: &str| {
            format!(r#"{{"command":"set","path":"/body/p[1]","props":{{"{key}":"{value}"}}}}"#)
        };
        let back = batch(&start, &format!("[{},{}]", item(second), item(first)));
        assert_eq!(
            get(&back, "/body/p[1]", key).as_deref(),
            Some(first),
            "{key}"
        );
        assert_eq!(xml(&back), xml(&start), "{key}");
    }
}

#[test]
fn selected_paragraphs_and_stories_take_the_keys() {
    let file = batch(
        &document(),
        r#"[
        {"command":"add","parent":"/","type":"header","props":{"text":"top"}},
        {"command":"set","path":"/header[1]/p[1]","props":{"font.cs":"Tahoma","bold.cs":true}},
        {"command":"set","path":"/body/p[style=Normal]","props":{"font.ea":"SimSun","size.cs":"9pt"}}
        ]"#,
    );
    assert_eq!(
        get(&file, "/header[1]/p[1]", "font.cs").as_deref(),
        Some("Tahoma")
    );
    for path in ["/body/p[1]", "/body/p[2]"] {
        assert_eq!(get(&file, path, "font.ea").as_deref(), Some("SimSun"));
        assert_eq!(get(&file, path, "size.cs").as_deref(), Some("9pt"));
    }
}

#[test]
fn a_dump_leaves_the_formatting_to_the_runs() {
    let file = set(&document(), "/body/p[1]", "font.cs", Some("Tahoma"));
    let items = file.dump().unwrap();
    let copy = litchi_ops::create(FileFormat::Docx)
        .unwrap()
        .batch(items.items(), BatchMode::Atomic)
        .unwrap()
        .file()
        .clone();
    assert_eq!(
        get(&copy, "/body/p[1]/r[2]", "font.cs").as_deref(),
        Some("Tahoma")
    );
    let paragraph = serde_json::to_string(&items.items()).unwrap();
    assert_eq!(paragraph.matches("Tahoma").count(), 2, "{paragraph}");
}

#[test]
fn a_senseless_value_is_refused() {
    for (key, value) in [
        ("font.csTheme", "huge"),
        ("size.cs", "big"),
        ("underline.color", "x"),
    ] {
        let error = document()
            .set("/body/p[1]", Props::new().with(Key::wire(key), value))
            .unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue, "{key}");
    }
}
