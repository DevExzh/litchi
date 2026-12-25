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

/// The codes and operands of the settings of each paragraph run in list
/// `id`, as the pages store them.
fn stored_settings(file: &File, id: u16) -> Vec<Vec<(u16, Vec<u8>)>> {
    let bytes = file.to_bytes().unwrap();
    let mut ole =
        litchi_cfb::OleFile::open(std::io::Cursor::new(bytes), Default::default()).unwrap();
    let word = ole.open_stream(&["WordDocument"]).unwrap();
    let u16_at = |at: usize| u16::from_le_bytes([word[at], word[at + 1]]);
    let table = if u16_at(10) & 0x200 == 0 {
        "0Table"
    } else {
        "1Table"
    };
    let table = ole.open_stream(&[table]).unwrap();
    let u32_in =
        |data: &[u8], at: usize| u32::from_le_bytes(data[at..at + 4].try_into().unwrap()) as usize;
    // PlcfBtePapx, pair 13 of FibRgFcLcb97.
    let (start, length) = (u32_in(&word, 258), u32_in(&word, 262));
    let pages = (length - 4) / 8;
    let mut found = Vec::new();
    for page in 0..pages {
        let number = u32_in(&table, start + 4 * (pages + 1) + 4 * page);
        let page = &word[512 * number..][..512];
        let runs = usize::from(page[511]);
        for run in 0..runs {
            let at = 2 * usize::from(page[4 * (runs + 1) + 13 * run]);
            if at == 0 {
                continue;
            }
            let papx = match usize::from(page[at]) {
                0 => &page[at + 2..][..2 * usize::from(page[at + 1])],
                words => &page[at + 1..][..2 * words - 1],
            };
            let body = &papx[2..];
            let sprms = litchi_doc::sprm::parse_sprms(body)
                .or_else(|_error| litchi_doc::sprm::parse_sprms(&body[..body.len() - 1]))
                .unwrap();
            let settings: Vec<_> = (sprms.iter())
                .map(|sprm| (sprm.opcode, sprm.operand.to_vec()))
                .collect();
            if settings.contains(&(0x460b, id.to_le_bytes().to_vec())) {
                found.push(settings);
            }
        }
    }
    found
}

/// Check that the list comes before all indents in `codes`, as in the files
/// of Word.
fn assert_list_first(file: &File, id: u16, codes: &[u16]) {
    let runs = stored_settings(file, id);
    assert!(!runs.is_empty());
    for run in runs {
        let list = run.iter().position(|(code, _)| *code == 0x460b).unwrap();
        assert_eq!(run[list - 1].0, 0x260a);
        for code in codes {
            let at = run.iter().position(|(other, _)| other == code);
            assert!(at.unwrap() > list, "{code:#06x} in {run:x?}");
        }
        assert_eq!(run.iter().filter(|(code, _)| *code == 0x460b).count(), 1);
    }
}

#[test]
fn a_list_is_stored_before_the_own_indents() {
    const INDENTS: &[u16] = &[0x840f, 0x845e];
    let set = |file: &File, path: &str, props: &[(&'static str, &'static str)]| {
        file.set(path, Props::from_wire(props.iter().copied()))
            .unwrap()
    };
    // Both in one command, in either order.
    for props in [
        [("indent", "100pt"), ("listStyle", "ordered")],
        [("listStyle", "ordered"), ("indent", "100pt")],
    ] {
        assert_list_first(&set(&plain(), SECOND, &props), 1, INDENTS);
    }
    // On a paragraph that already has indents.
    let indented = set(
        &plain(),
        SECOND,
        &[("indent", "100pt"), ("firstLineIndent", "-20pt")],
    );
    let listed = set(&indented, SECOND, &[("listStyle", "ordered")]);
    assert_list_first(&listed, 1, &[0x840f, 0x845e, 0x8411, 0x8460]);
    assert_eq!(prop(&listed, SECOND, "indent").as_deref(), Some("100pt"));
    // Another level, another list and none.
    let deeper = set(&listed, SECOND, &[("numLevel", "2")]);
    assert_list_first(&deeper, 1, INDENTS);
    let other = set(&deeper, SECOND, &[("start", "7")]);
    assert_list_first(&other, 2, INDENTS);
    let none = set(&other, SECOND, &[("listStyle", "none")]);
    assert_list_first(&none, 0, INDENTS);
    assert_eq!(prop(&none, SECOND, "indent").as_deref(), Some("100pt"));
}

#[test]
fn a_new_start_in_a_word_file_leaves_the_own_indents_last() {
    let bytes = include_bytes!("../../../test-data/poi/test-data/document/saved-by-table.doc");
    let file = open_bytes(bytes.to_vec()).unwrap();
    let path = "/body/p[236]";
    let before: u16 = prop(&file, path, "numId").unwrap().parse().unwrap();
    let edited = file.set(path, Props::from_wire([("start", "7")])).unwrap();
    let after: u16 = prop(&edited, path, "numId").unwrap().parse().unwrap();
    assert_ne!(before, after);
    assert_list_first(&edited, after, &[0x840f, 0x8411]);
}

#[test]
fn a_word_file_with_padded_paragraph_settings_takes_lists() {
    let bytes = include_bytes!("../../../test-data/poi/test-data/document/test.doc");
    let file = open_bytes(bytes.to_vec()).unwrap();
    let mut listed = file.clone();
    for path in [FIRST, SECOND] {
        listed = listed
            .set(path, Props::from_wire([("listStyle", "ordered")]))
            .unwrap();
        listed = open_bytes(listed.to_bytes().unwrap()).unwrap();
    }
    assert_eq!(labels(&listed)[..2], ["1.", "2."]);
    let started = listed
        .set(SECOND, Props::from_wire([("start", "4")]))
        .unwrap();
    assert_eq!(labels(&started)[..2], ["1.", "4."]);
    let cleared = started
        .set(SECOND, Props::from_wire([("listStyle", "none")]))
        .unwrap();
    assert_eq!(labels(&cleared)[..2], ["1.", ""]);
    // There is no such list, which does not mean that the file is damaged.
    let error = file
        .set(FIRST, Props::from_wire([("numId", "1")]))
        .unwrap_err();
    assert_ne!(error.code(), Code::CorruptFile);
}
