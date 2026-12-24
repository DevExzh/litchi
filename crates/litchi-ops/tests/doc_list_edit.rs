//! Editable paragraph numbering in binary Word documents.
#![cfg(feature = "doc")]
use litchi_core::FileFormat;
use litchi_doc::{Builder, Package};
use litchi_ops::{BatchMode, Code, File, Key, NewNode, Props, batch, create, open_bytes};

const FIRST: &str = "/body/p[1]";
const SECOND: &str = "/body/p[2]";

fn plain() -> File {
    let mut writer = Builder::new();
    for text in ["One", "Two", "Three", "Last"] {
        writer.add_paragraph(text).unwrap();
    }
    open_bytes(writer.build().unwrap().to_bytes().unwrap()).unwrap()
}

fn prop(file: &File, path: &str, key: &str) -> Option<String> {
    let node = file.get(path).unwrap();
    node.view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .map(|p| p.to_string())
}

fn labels(file: &File) -> Vec<String> {
    let native = Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
    native
        .document()
        .elements_with_list_labels()
        .unwrap()
        .into_iter()
        .map(|e| {
            e.label
                .map(|s| s.unwrap().text().to_owned())
                .unwrap_or_default()
        })
        .collect()
}

#[test]
fn independent_sequences_and_exact_undo() {
    let file = plain();
    let json = br#"[
        {"command":"set","path":"/body/p[1]","props":{"start":5,"listStyle":"decimal"}},
        {"command":"set","path":"/body/p[2]","props":{"listStyle":"ordered"}},
        {"command":"set","path":"/body/p[3]","props":{"listStyle":"ul"}},
        {"command":"set","path":"/body/p[4]","props":{"numId":1,"ilvl":0}}
    ]"#;
    let commands = batch::from_bytes(json, &batch::SourceLimits::default()).unwrap();
    let result = file.batch(&commands, BatchMode::Atomic).unwrap();
    assert_eq!(result.diagnostics().commits(), 1);
    let edited = result.file();
    assert_eq!(labels(edited), ["5.", "6.", "•", "7."]);
    assert_eq!(prop(edited, SECOND, "numId").as_deref(), Some("1"));
    assert_eq!(
        prop(edited, "/numbering/abstractNum[1]/level[1]", "indent").as_deref(),
        Some("720")
    );
    assert_eq!(
        prop(edited, "/numbering/abstractNum[1]/level[1]", "hanging").as_deref(),
        Some("360")
    );
    let original = result.patch().inverse().apply(edited).unwrap();
    assert!(original.to_bytes().unwrap() == file.to_bytes().unwrap());
    let dump = edited.dump().unwrap();
    let replay = create(FileFormat::Doc)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(labels(replay.file()), labels(edited));
    assert_eq!(replay.file().dump().unwrap().items(), dump.items());
    let restart = edited
        .set(SECOND, Props::from_wire([("start", "23")]))
        .unwrap();
    assert_eq!(labels(&restart), ["5.", "23.", "•", "6."]);
    let clear = restart
        .set(FIRST, Props::from_wire([("listStyle", "remove")]))
        .unwrap();
    assert_eq!(labels(&clear), ["", "23.", "•", "5."]);
}

#[test]
fn adding_levels_and_equal_assignments() {
    let file = create(FileFormat::Doc).unwrap();
    let added = file
        .add(
            "/body",
            NewNode::wire("paragraph")
                .prop(Key::wire("text"), "Hello")
                .prop(Key::wire("listStyle"), "ordered")
                .prop(Key::wire("numLevel"), "8")
                .prop(Key::wire("start"), "7"),
        )
        .unwrap();
    let reopened = open_bytes(added.to_bytes().unwrap()).unwrap();
    assert_eq!(labels(&reopened), ["", "vii."]);
    for (key, value) in [
        ("listStyle", "ordered"),
        ("start", "7"),
        ("numLevel", "8"),
        ("numId", "1"),
    ] {
        assert_eq!(prop(&reopened, SECOND, key).as_deref(), Some(value));
        let same = reopened
            .set(SECOND, Props::from_wire([(key, value)]))
            .unwrap();
        assert!(
            same.to_bytes().unwrap() == reopened.to_bytes().unwrap(),
            "{key}"
        );
    }
    for keys in [
        [("ilvl", "2"), ("numId", "1")],
        [("numId", "1"), ("ilvl", "2")],
    ] {
        let nested = reopened.set(SECOND, Props::from_wire(keys)).unwrap();
        assert_eq!(labels(&nested), ["", "i."]);
        assert_eq!(prop(&nested, SECOND, "numLevel").as_deref(), Some("2"));
    }
}

#[test]
fn changes_see_staged_list_and_level() {
    let file = plain();
    let commands = batch::from_bytes(
        br#"[
        {"command":"set","path":"/body/p[1]","props":{"listStyle":"ordered"}},
        {"command":"set","path":"/body/p[2]","props":{"listStyle":"bullet"}},
        {"command":"set","path":"/body/p[1]","props":{"numId":2}},
        {"command":"set","path":"/body/p[1]","props":{"numId":1}},
        {"command":"set","path":"/body/p[1]","props":{"level":1}},
        {"command":"set","path":"/body/p[1]","props":{"listLevel":0}},
        {"command":"set","path":"/body/p[1]","props":{"start":3}},
        {"command":"set","path":"/body/p[1]","props":{"start":1}},
        {"command":"set","path":"/body/p[2]","props":{"listStyle":"ordered"}},
        {"command":"set","path":"/body/p[2]","props":{"listStyle":"unordered"}}
    ]"#,
        &batch::SourceLimits::default(),
    )
    .unwrap();
    let staged = file.batch(&commands, BatchMode::Atomic).unwrap();
    assert_eq!(labels(staged.file()), ["1.", "•", "", ""]);
    assert_eq!(prop(staged.file(), FIRST, "numLevel").as_deref(), Some("0"));
}

#[test]
fn rejects_invalid_missing_and_conflicting_values() {
    let file = plain();
    for (key, value, code) in [
        ("numLevel", "9", Code::InvalidValue),
        ("start", "32768", Code::InvalidValue),
        ("numId", "2047", Code::InvalidValue),
        ("nUmId", "1", Code::UnsupportedProperty),
        ("ILVL", "1", Code::UnsupportedProperty),
    ] {
        let error = file
            .set(FIRST, Props::from_wire([(key, value), ("align", "center")]))
            .unwrap_err();
        assert_eq!(error.code(), code, "{error}");
        assert_eq!(
            error.property().map(|k| k.as_str().to_owned()),
            Some(key.to_owned())
        );
    }
    for pair in [
        [("ilvl", "2"), ("numLevel", "2")],
        [("numLevel", "2"), ("ilvl", "2")],
        [("listStyle", "none"), ("start", "4")],
        [("start", "4"), ("listStyle", "none")],
    ] {
        assert_eq!(
            file.set(FIRST, Props::from_wire(pair)).unwrap_err().code(),
            Code::UnsupportedProperty
        );
    }
}

#[test]
fn word_lists_keep_their_existing_definitions() {
    let bytes = include_bytes!("../../../test-data/ole/doc/Lists.doc");
    let file = open_bytes(bytes.to_vec()).unwrap();
    let before = labels(&file);
    let edited = file
        .set(
            SECOND,
            Props::from_wire([("listStyle", "ordered"), ("start", "6")]),
        )
        .unwrap();
    let mut expected = before;
    expected[1] = "6.".into();
    assert_eq!(labels(&edited), expected);
    assert_eq!(
        prop(&edited, "/numbering", "numCount").as_deref(),
        Some("6")
    );
}

#[test]
fn selector_continuation_and_inherited_numbering() {
    use litchi_doc::writer::{
        ListFormatOverride, ListLevel, ListStructure, NumberFormat, StyleDefinition,
    };
    use litchi_doc::{CharacterFormatting, ParagraphFormatting, StyleKind};
    let mut writer = Builder::new();
    let mut def = ListStructure::new(43);
    def.add_level(ListLevel::new(3, NumberFormat::Arabic));
    writer.add_list(def);
    writer.add_list_override(ListFormatOverride::new(43, 1));
    let index = writer
        .add_style(
            StyleDefinition::new(StyleKind::Paragraph, "Steps")
                .with_base_style(0)
                .with_property_sets(vec![vec![0x0a, 0x26, 0, 0x0b, 0x46, 1, 0], Vec::new()]),
        )
        .unwrap();
    writer
        .add_paragraph_with_format(
            "First",
            CharacterFormatting::default(),
            ParagraphFormatting {
                style_index: Some(index),
                ..Default::default()
            },
        )
        .unwrap();
    writer.add_paragraph("Second").unwrap();
    let file = open_bytes(writer.build().unwrap().to_bytes().unwrap()).unwrap();
    assert_eq!(labels(&file), ["3.", ""]);
    let all = file
        .set("/body > p", Props::from_wire([("listStyle", "ordered")]))
        .unwrap();
    assert_eq!(labels(&all), ["3.", "4."]);
    let cleared = all.set(FIRST, Props::from_wire([("numId", "0")])).unwrap();
    assert_eq!(labels(&cleared), ["", "3."]);
    assert_eq!(prop(&cleared, FIRST, "styleName").as_deref(), Some("Steps"));
    for pair in [
        [("numId", "1"), ("ilvl", "2")],
        [("ilvl", "2"), ("numId", "1")],
    ] {
        let err = cleared.set(FIRST, Props::from_wire(pair)).unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedProperty);
        assert_eq!(err.property().unwrap().as_str(), "ilvl");
    }
}

#[test]
fn batch_reports_the_first_unavailable_binding() {
    let input = plain();
    let commands = batch::from_bytes(
        br#"[
        {"command":"set","path":"/body/p[1]","props":{"listStyle":"bullet"}},
        {"command":"set","path":"/body/p[2]","props":{"numId":4}}
    ]"#,
        &batch::SourceLimits::default(),
    )
    .unwrap();
    let error = input.batch(&commands, BatchMode::Atomic).unwrap_err();
    assert_eq!(error.item(), Some(1));
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert_eq!(labels(&input), ["", "", "", ""]);
}

#[test]
fn list_instance_uses_its_own_start_and_retargets_only_its_users() {
    let file = plain()
        .set(FIRST, Props::from_wire([("listStyle", "ordered")]))
        .unwrap()
        .set("/body/p[4]", Props::from_wire([("listStyle", "bullet")]))
        .unwrap();
    let added = file
        .add(
            "/numbering",
            NewNode::wire("num")
                .prop(Key::wire("abstractNumId"), 0i64)
                .prop(Key::wire("start"), 8i64)
                .prop(Key::wire("startOverride.2"), 12i64),
        )
        .unwrap();
    let instance = "/numbering/num[3]";
    assert_eq!(
        prop(&added, instance, "startOverride.2").as_deref(),
        Some("12")
    );
    let linked = added
        .set(SECOND, Props::from_wire([("numId", "3")]))
        .unwrap();
    assert_eq!(labels(&linked), ["1.", "8.", "", "•"]);
    let same = linked
        .set(instance, Props::from_wire([("abstractNumId", "0")]))
        .unwrap();
    assert!(linked.to_bytes().unwrap() == same.to_bytes().unwrap());
    let changed = linked
        .set(instance, Props::from_wire([("abstractNumId", "1")]))
        .unwrap();
    assert_eq!(labels(&changed), ["1.", "•", "", "•"]);
    let continued = changed
        .add(
            "/numbering",
            NewNode::wire("num")
                .prop(Key::wire("abstractNumId"), 0i64)
                .prop(Key::wire("continue"), true),
        )
        .unwrap();
    let linked = continued
        .set("/body/p[3]", Props::from_wire([("numId", "4")]))
        .unwrap();
    assert_eq!(labels(&linked), ["1.", "•", "2.", "•"]);
    let dump = linked.dump().unwrap();
    let replay = create(FileFormat::Doc)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(labels(replay.file()), labels(&linked));
}

#[test]
fn an_inherited_list_on_insertion_still_ends_the_preceding_mark() {
    let first = create(FileFormat::Doc)
        .unwrap()
        .set(
            FIRST,
            Props::from_wire([("listStyle", "ordered"), ("text", "First")]),
        )
        .unwrap();
    let added = first
        .add(
            "/body",
            NewNode::wire("paragraph")
                .prop(Key::wire("text"), "Second")
                .prop(Key::wire("listStyle"), "ordered"),
        )
        .unwrap();
    assert_eq!(labels(&added), ["1.", "2."]);
    // The original blank paragraph's mark is the first UTF-16 unit in
    // physical order. Text replacement places its text in another piece.
    let bytes = added.to_bytes().unwrap();
    let doc = Package::from_bytes(&bytes).unwrap().document();
    let table = if doc.fib().which_table_stream() {
        "1Table"
    } else {
        "0Table"
    };
    let table = litchi_cfb::OleFile::open(std::io::Cursor::new(bytes), Default::default())
        .unwrap()
        .open_stream(&[table])
        .unwrap();
    let (offset, len) = doc.fib().get_table_pointer(13).unwrap();
    let u32_at =
        |bytes: &[u8], i: usize| u32::from_le_bytes(bytes[i..i + 4].try_into().unwrap()) as usize;
    let page = u32_at(&table, (offset + (len + 4) / 2) as usize) * 512;
    assert_eq!(
        u32_at(doc.word_document(), page + 4),
        u32_at(doc.word_document(), page) + 2
    );
}
