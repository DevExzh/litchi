use crate::{Code, File, NewNode, layout, prop, reopen};
use litchi_ops::{Key, Props, create};

const PATH: &str = "/body/p[1]";
const VALUES: [(&str, &str); 8] = [
    ("lineSpacing", "16pt"),
    ("lineRule", "atLeast"),
    ("spaceBeforeLines", "50"),
    ("spaceAfterLines", "75"),
    ("leftChars", "200"),
    ("rightChars", "100"),
    ("hangingChars", "50"),
    ("textAlignment", "center"),
];

fn check(doc: &File) {
    for (key, value) in VALUES {
        assert_eq!(prop(doc, PATH, key).as_deref(), Some(value), "{key}");
    }
}

#[test]
fn paragraph_units_are_local_and_replayable() {
    let doc = create(litchi_core::FileFormat::Doc)
        .unwrap()
        .set(PATH, Props::from_wire([("text", "before")]))
        .unwrap()
        .add(
            "/body",
            NewNode::wire("paragraph").prop(Key::wire("text"), "after"),
        )
        .unwrap()
        .file;
    let mut values = VALUES;
    for _ in 0..2 {
        values.reverse();
        let changed = doc
            .edit(|tx| tx.set(PATH, Props::from_wire(values)))
            .unwrap();
        let saved = reopen(changed.file());
        check(&saved);
        check(&layout::replay(&saved));
        assert_eq!(prop(&saved, "/body/p[2]", "leftChars"), None);
        assert_eq!(
            saved
                .set(PATH, Props::from_wire(values))
                .unwrap()
                .to_bytes()
                .unwrap(),
            saved.to_bytes().unwrap()
        );
        assert_eq!(
            changed
                .patch()
                .inverse()
                .apply(changed.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            doc.to_bytes().unwrap()
        );
        let again = saved
            .edit(|tx| {
                tx.set(
                    PATH,
                    Props::from_wire([
                        ("lineSpacing", "150%"),
                        ("spaceBeforeLines", "25"),
                        ("spaceAfterLines", "0"),
                        ("leftChars", "0"),
                        ("rightChars", "0"),
                        ("firstLineChars", "25"),
                        ("textAlignment", "auto"),
                    ]),
                )?;
                tx.set(PATH, Props::from_wire(values))
            })
            .unwrap();
        check(&reopen(again.file()));
    }
}

#[test]
fn adding_a_formatted_paragraph_keeps_the_initial_text() {
    let mut props = Props::from_wire(VALUES);
    props.push(Key::wire("text"), "hello");
    let doc = create(litchi_core::FileFormat::Doc)
        .unwrap()
        .add(
            "/body",
            NewNode::wire("paragraph").with_props(props).unwrap(),
        )
        .unwrap()
        .file;
    let saved = reopen(&doc);
    assert_eq!(crate::text(&saved, "/body/p[2]"), "hello");
    for (key, value) in VALUES {
        assert_eq!(
            prop(&saved, "/body/p[2]", key).as_deref(),
            Some(value),
            "{key}"
        );
    }
}

#[test]
fn units_conflict_before_staging_in_either_order() {
    let doc = create(litchi_core::FileFormat::Doc).unwrap();
    for mut values in [
        [("firstLineChars", "100"), ("hangingChars", "25")],
        [("lineSpacing", "2x"), ("lineRule", "exact")],
        [("spaceBefore", "13pt"), ("spaceBeforeLines", "100")],
    ] {
        for _ in 0..2 {
            values.reverse();
            let error = doc.set(PATH, Props::from_wire(values)).unwrap_err();
            assert_eq!(error.code(), Code::UnsupportedProperty);
            assert!(
                values
                    .iter()
                    .any(|(key, _)| Some(*key) == error.property_wire())
            );
        }
    }
}

#[test]
fn paragraph_mark_formatting_is_independent_of_adjacent_text() {
    let values = [
        ("markRPr.bold", "true"),
        ("markRPr.size", "18pt"),
        ("markRPr.italic", "true"),
        ("markRPr.underline", "double"),
    ];
    let doc = create(litchi_core::FileFormat::Doc)
        .unwrap()
        .set(PATH, Props::from_wire([("text", "before")]))
        .unwrap();
    let result = doc
        .edit(|tx| {
            tx.add(
                "/body",
                NewNode::wire("paragraph")
                    .prop(Key::wire("text"), "after")
                    .prop(Key::wire("markRPr.size"), "24pt"),
            )?;
            tx.set(PATH, Props::from_wire(values))
        })
        .unwrap();
    let file = reopen(result.file());
    for (key, v) in values {
        assert_eq!(prop(&file, PATH, key).as_deref(), Some(v), "{key}");
    }
    assert_eq!(
        prop(&file, "/body/p[2]", "markRPr.size").as_deref(),
        Some("24pt")
    );
    for run in ["/body/p[1]/r[1]", "/body/p[2]/r[1]"] {
        assert_ne!(prop(&file, run, "bold").as_deref(), Some("true"), "{run}");
        assert_ne!(prop(&file, run, "size").as_deref(), Some("18pt"));
    }
    assert_eq!(
        file.set(PATH, Props::from_wire(values))
            .unwrap()
            .to_bytes()
            .unwrap(),
        file.to_bytes().unwrap()
    );
    assert_eq!(
        result
            .patch()
            .inverse()
            .apply(result.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        doc.to_bytes().unwrap()
    );
    let copy = layout::replay(&file);
    assert_eq!(prop(&copy, PATH, "markRPr.bold").as_deref(), Some("true"));
}

#[test]
fn switching_character_style_keeps_explicit_off_even_when_initially_plain() {
    let doc = create(litchi_core::FileFormat::Doc)
        .unwrap()
        .add(
            "/styles",
            NewNode::wire("style")
                .prop(Key::wire("name"), "Emphatic")
                .prop(Key::wire("type"), "character")
                .prop(Key::wire("bold"), true),
        )
        .unwrap()
        .file
        .add(
            "/body",
            NewNode::wire("paragraph").prop(Key::wire("text"), "First"),
        )
        .unwrap()
        .file;
    let mut values = [("rStyle", "Emphatic"), ("bold", "false")];
    for _ in 0..2 {
        values.reverse();
        let props = Props::from_wire(values);
        let edited = doc.set("/body/p[2]", props.clone()).unwrap();
        let saved = reopen(&edited);
        assert_eq!(
            prop(&saved, "/body/p[2]/r[1]", "rStyle").as_deref(),
            Some("Emphatic")
        );
        assert_eq!(
            prop(&saved, "/body/p[2]/r[1]", "bold").as_deref(),
            Some("false")
        );
        assert_eq!(
            saved.set("/body/p[2]", props).unwrap().to_bytes().unwrap(),
            saved.to_bytes().unwrap()
        );
    }
}

#[test]
fn setting_mark_and_text_on_an_empty_paragraph_does_not_format_the_text() {
    let doc = create(litchi_core::FileFormat::Doc).unwrap();
    let mut keys = [("text", "Test"), ("markRPr.bold", "true")];
    for _ in 0..2 {
        keys.reverse();
        let saved = reopen(&doc.set(PATH, Props::from_wire(keys)).unwrap());
        assert_eq!(prop(&saved, PATH, "markRPr.bold").as_deref(), Some("true"));
        assert_ne!(
            prop(&saved, "/body/p[1]/r[1]", "bold").as_deref(),
            Some("true")
        );
    }
}

#[test]
fn a_mark_remains_addressable_when_the_text_uses_the_same_format() {
    let file = create(litchi_core::FileFormat::Doc)
        .unwrap()
        .add(
            "/body",
            NewNode::wire("paragraph")
                .prop(Key::wire("text"), "Test")
                .prop(Key::wire("markRPr.bold"), true)
                .prop(Key::wire("bold"), true),
        )
        .unwrap()
        .file;
    let file = reopen(&file);
    assert_eq!(
        prop(&file, "/body/p[2]", "markRPr.bold").as_deref(),
        Some("true")
    );
    let copy = layout::replay(&file);
    assert_eq!(
        prop(&copy, "/body/p[2]", "markRPr.bold").as_deref(),
        Some("true")
    );
    let changed = copy
        .set("/body/p[2]", Props::from_wire([("markRPr.bold", "false")]))
        .unwrap();
    assert_eq!(
        prop(&changed, "/body/p[2]/r[1]", "bold").as_deref(),
        Some("true")
    );
    assert_eq!(
        prop(&changed, "/body/p[2]", "markRPr.bold").as_deref(),
        Some("false")
    );
}

fn character_style() -> File {
    create(litchi_core::FileFormat::Doc)
        .unwrap()
        .add(
            "/styles",
            NewNode::wire("style")
                .prop(Key::wire("type"), "character")
                .prop(Key::wire("name"), "Firefly")
                .prop(Key::wire("bold"), true),
        )
        .unwrap()
        .file
}

#[test]
fn character_style_applies_with_a_paragraph_style_and_overrides() {
    let doc = character_style()
        .set(PATH, Props::from_wire([("text", "Alpha")]))
        .unwrap();
    for mut keys in [
        vec![("style", "Normal"), ("rStyle", "Firefly")],
        vec![
            ("style", "Normal"),
            ("rStyle", "Firefly"),
            ("bold", "false"),
        ],
    ] {
        for _ in 0..2 {
            keys.reverse();
            let saved = reopen(&doc.set(PATH, Props::from_wire(keys.clone())).unwrap());
            assert_eq!(
                prop(&saved, "/body/p[1]/r[1]", "rStyle").as_deref(),
                Some("Firefly")
            );
            assert_eq!(
                prop(&saved, "/body/p[1]/r[1]", "bold").as_deref(),
                Some(if keys.len() == 2 { "true" } else { "false" })
            );
        }
    }
}

#[test]
fn character_style_applies_to_supplied_initial_text() {
    let doc = character_style();
    let mut keys = [("rStyle", "Firefly"), ("text", "Alpha"), ("bold", "false")];
    for _ in 0..2 {
        keys.reverse();
        let saved = reopen(&doc.set(PATH, Props::from_wire(keys)).unwrap());
        assert_eq!(crate::text(&saved, PATH), "Alpha");
        assert_eq!(
            prop(&saved, "/body/p[1]/r[1]", "rStyle").as_deref(),
            Some("Firefly")
        );
        assert_eq!(
            prop(&saved, "/body/p[1]/r[1]", "bold").as_deref(),
            Some("false")
        );
    }
}
#[test]
fn misplaced_paragraph_keys_only_skip_the_named_key() {
    use litchi_ops::{
        BatchItem,
        batch::{Options, Unsupported},
    };
    let doc = character_style()
        .set(PATH, Props::from_wire([("text", "Alpha")]))
        .unwrap()
        .add("/", NewNode::wire("header").prop(Key::wire("text"), "Head"))
        .unwrap()
        .file;
    for (path, key, v, good) in [
        ("/body/p[1]/r[1]", "LeFtChArS", "100", ("italic", "true")),
        (
            "/header[1]/p[1]",
            "MaRkRpR.bold",
            "true",
            ("text", "Changed"),
        ),
        (PATH, "RsTyLe", "Missing", ("text", "Changed")),
    ] {
        let mut props = Props::from_wire([(key, v), good]);
        if path == PATH {
            props.push(Key::wire("style"), "Normal");
        }
        let mut item = BatchItem::new("set");
        item.path = Some(path.into());
        item.props = Some(props);
        let edit = doc
            .apply_with(&item, &Options::new().unsupported(Unsupported::Warn))
            .unwrap();
        assert_eq!(edit.value().warnings[0].property_wire(), Some(key));
        if good.0 == "text" {
            assert_eq!(crate::text(edit.file(), path), good.1);
        } else {
            assert_eq!(prop(edit.file(), path, good.0).as_deref(), Some(good.1));
        }
    }
}
#[test]
fn a_mark_is_not_an_insertion_template_for_visible_text() {
    let plain = create(litchi_core::FileFormat::Doc).unwrap();
    let mark = Props::from_wire([("markRPr.bold", "true"), ("markRPr.size", "28pt")]);
    let marked = plain.set(PATH, mark.clone()).unwrap();
    let typed = marked
        .set(PATH, Props::from_wire([("text", "Alpha")]))
        .unwrap();
    let filled = plain
        .set(PATH, Props::from_wire([("text", "Alpha")]))
        .unwrap()
        .set(PATH, mark)
        .unwrap();
    let added = filled
        .add("/body", NewNode::wire("p").prop(Key::wire("text"), "Bravo"))
        .unwrap()
        .file;
    let grouped = filled
        .edit(|tx| {
            for name in ["Bravo", "Charlie"] {
                tx.add("/body", NewNode::wire("p").prop(Key::wire("text"), name))?;
            }
            Ok::<_, litchi_ops::Error>(())
        })
        .unwrap();
    for (doc, n) in [(&added, 2), (grouped.file(), 3), (&typed, 1)] {
        let path = format!("/body/p[{n}]/r[1]");
        assert_ne!(prop(doc, &path, "bold").as_deref(), Some("true"), "{path}");
        assert_ne!(prop(doc, &path, "size").as_deref(), Some("28pt"));
        assert_eq!(prop(doc, PATH, "markRPr.size").as_deref(), Some("28pt"));
    }
}

#[test]
fn shared_character_format_continues_on_an_appended_paragraph() {
    let mut builder = litchi_doc::Builder::new();
    builder
        .add_paragraph_with_format(
            "Alpha",
            litchi_doc::writer::CharacterFormatting {
                bold: Some(true),
                ..Default::default()
            },
            Default::default(),
        )
        .unwrap();
    let added = layout::built(builder)
        .add(
            "/body",
            NewNode::wire("paragraph").prop(Key::wire("text"), "Bravo"),
        )
        .unwrap()
        .file;
    assert_eq!(
        prop(&added, "/body/p[2]/r[1]", "bold").as_deref(),
        Some("true")
    );
}
#[test]
fn a_new_final_paragraph_updates_the_extra_document_mark() {
    let source = create(litchi_core::FileFormat::Doc)
        .unwrap()
        .add(
            "/body",
            NewNode::wire("paragraph").prop(Key::wire("text"), "Second"),
        )
        .unwrap()
        .file
        .add(
            "/",
            NewNode::wire("header").prop(Key::wire("text"), "Header"),
        )
        .unwrap()
        .file
        .set(
            PATH,
            Props::from_wire([("text", "First"), ("markRPr.size", "16pt")]),
        )
        .unwrap()
        .set("/body/p[2]", Props::from_wire([("markRPr.size", "42pt")]))
        .unwrap();
    for (doc, path) in [
        (source.remove("/body/p[2]").unwrap(), PATH),
        (
            source.move_to(PATH, litchi_ops::Placement::End).unwrap(),
            "/body/p[2]",
        ),
    ] {
        let before = doc.to_bytes().unwrap();
        let same = doc
            .set(path, Props::from_wire([("markRPr.size", "16pt")]))
            .unwrap();
        assert!(same.to_bytes().unwrap() == before, "{path}");
    }
}
#[test]
fn equivalent_word_mark_colors_and_font_indices_keep_the_source_bytes() {
    for (bytes, path, key, value) in [
        (
            include_bytes!("../../../../../test-data/ole/doc/HeaderFooterProblematic.doc")
                .as_slice(),
            "/body/p[2]",
            "markRPr.color",
            "#000000",
        ),
        (
            include_bytes!("../../../../../test-data/ole/doc/pictures_escher.doc").as_slice(),
            "/body/p[8]",
            "markRPr.font.ascii",
            "Arial",
        ),
        (
            include_bytes!("../../../../../test-data/ole/doc/pictures_escher.doc").as_slice(),
            "/body/p[8]",
            "markRPr.font.hAnsi",
            "Arial",
        ),
        (
            include_bytes!("../../../../../test-data/ole/doc/pictures_escher.doc").as_slice(),
            "/body/p[8]",
            "markRPr.font.latin",
            "Arial",
        ),
    ] {
        let doc = crate::open_bytes(bytes.to_vec()).unwrap();
        assert_eq!(prop(&doc, path, key).as_deref(), Some(value));
        let saved = doc.set(path, Props::from_wire([(key, value)])).unwrap();
        assert!(bytes == saved.to_bytes().unwrap(), "{key}");
    }
}
#[test]
fn word_mark_toggles_use_the_character_style_without_adding_inherited_keys() {
    let doc = character_style()
        .set(
            PATH,
            Props::from_wire([
                ("text", "Alpha"),
                ("leftChars", "150"),
                ("markRPr.rStyle", "Firefly"),
                ("markRPr.bold", "false"),
            ]),
        )
        .unwrap();
    let mut bytes = doc.to_bytes().unwrap();
    let at = bytes
        .windows(7)
        .rposition(|w| w[..2] == [0x30, 0x4a] && w[4..] == [0x35, 8, 0])
        .unwrap();
    bytes[at + 6] = 0x81;
    let source = crate::open_bytes(bytes.clone()).unwrap();
    assert_eq!(
        prop(&source, PATH, "markRPr.bold").as_deref(),
        Some("false")
    );
    assert_eq!(source.query("p[markRPr.bold=true]").unwrap().count(), 0);
    assert!(
        source
            .set(PATH, Props::from_wire([("markRPr.bold", "false")]))
            .unwrap()
            .to_bytes()
            .unwrap()
            == bytes
    );
    let dump = source.dump().unwrap();
    let replay = create(litchi_core::FileFormat::Doc)
        .unwrap()
        .batch(dump.items(), litchi_ops::BatchMode::Atomic)
        .unwrap();
    assert_eq!(
        prop(replay.file(), PATH, "markRPr.bold").as_deref(),
        Some("false")
    );
}
#[test]
fn line_units_preserve_and_update_the_word_point_fallbacks() {
    let doc = create(litchi_core::FileFormat::Doc).unwrap();
    let mut values = [
        ("spaceAfterLines", "75"),
        ("spaceBeforeLines", "150"),
        ("spaceBefore", "18pt"),
        ("spaceAfter", "9pt"),
    ];
    for _ in 0..2 {
        values.reverse();
        let saved = doc.set(PATH, Props::from_wire(values)).unwrap();
        let back = layout::replay(&saved);
        for (k, v) in values {
            assert_eq!(prop(&back, PATH, k).as_deref(), Some(v));
        }
        let changed = saved
            .set(PATH, Props::from_wire([("spaceBeforeLines", "500")]))
            .unwrap();
        assert_eq!(prop(&changed, PATH, "spaceBefore").as_deref(), Some("60pt"));
    }
}

#[test]
fn conflicting_line_distances_name_the_second_spelling() {
    let doc = create(litchi_core::FileFormat::Doc).unwrap();
    let mut values = [("SpaceAfter", "20pt"), ("SPaceAfterLINES", "50")];
    for _ in 0..2 {
        values.reverse();
        let error = doc.set(PATH, Props::from_wire(values)).unwrap_err();
        assert_eq!(error.property_wire(), Some(values[1].0));
    }
}

#[test]
fn an_implicit_document_terminator_accepts_the_final_paragraph_mark() {
    let doc = crate::open_bytes(
        include_bytes!("../../../../../test-data/ole/doc/watermark.doc").to_vec(),
    )
    .unwrap();
    let path = "/body/p[16]";
    let mark = Props::from_wire([("markRPr.size", "32pt")]);
    let saved = doc.set(path, mark.clone()).unwrap();
    assert_eq!(prop(&saved, path, "markRPr.size").as_deref(), Some("32pt"));
    assert!(saved.set(path, mark).unwrap().to_bytes().unwrap() == saved.to_bytes().unwrap());
    let moved = doc.move_to(PATH, litchi_ops::Placement::End).unwrap();
    assert_eq!(crate::text(&moved, path), crate::text(&doc, PATH));
}
