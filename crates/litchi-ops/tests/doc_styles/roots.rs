//! Document defaults and the direct formatting of parentless styles.
use super::*;

fn replay(file: &File) -> File {
    let dump = file.dump().unwrap();
    create(FileFormat::Doc)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap()
        .into_file()
}

fn private_style(normal: &[(&str, &str)]) -> File {
    let mut items = vec![
        set("/body/p[1]", &[("text", "Hello")]),
        add(&[
            ("name", "Private"),
            ("size", "27pt"),
            ("bold", "true"),
            ("color", "#ABCDEF"),
        ]),
    ];
    let mut second = BatchItem::new("add");
    second.parent = Some("/body".into());
    second.kind = Some("paragraph".into());
    second.props = Some(Props::from_wire([("text", "Second"), ("style", "Private")]));
    items.push(second);
    if !normal.is_empty() {
        items.push(set(NORMAL, normal));
    }
    create(FileFormat::Doc)
        .unwrap()
        .batch(&items, BatchMode::Atomic)
        .unwrap()
        .into_file()
}

#[test]
fn header_fonts_do_not_select_a_private_style() {
    for face in ["font", "font.ea", "font.cs", "font.hAnsi"] {
        let file = private_style(&[(face, "Arial")]);
        for doc in [&file, &replay(&file)] {
            for key in [
                "docDefaults.fontSize",
                "docDefaults.bold",
                "docDefaults.color",
            ] {
                assert_eq!(read(doc, "/", key), None, "{face} {key}");
            }
            for (key, value) in [("size", "27pt"), ("bold", "true"), ("color", "#ABCDEF")] {
                assert_eq!(read(doc, "/body/p[1]/r[1]", key), None, "{face} {key}");
                check(doc, "/styles/Private", key, value);
                check(doc, "/body/p[2]/r[1]", key, value);
            }
        }
    }
}

#[test]
fn default_faces_and_normal_faces_are_independent() {
    let initial = create(FileFormat::Doc).unwrap();
    let first = initial
        .apply(set(
            NORMAL,
            &[
                ("font", "Arial"),
                ("font.ea", "SimSun"),
                ("font.cs", "Tahoma"),
            ],
        ))
        .unwrap();
    let change = set(
        "/",
        &[
            ("docDefaults.font", "Georgia"),
            ("docDefaults.font.eastAsia", "SimHei"),
        ],
    );
    let after = first.file().apply(&change).unwrap();
    for file in [after.file(), &replay(after.file())] {
        check(file, "/", "docDefaults.font", "Georgia");
        check(file, "/", "docDefaults.font.eastAsia", "SimHei");
        check(file, NORMAL, "font", "Arial");
        check(file, NORMAL, "font.ea", "SimSun");
        check(file, NORMAL, "font.cs", "Tahoma");
    }
    assert!(after.file().apply(&change).unwrap().patch().is_noop());
    assert_eq!(
        after
            .patch()
            .inverse()
            .apply(after.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        first.file().to_bytes().unwrap()
    );
}

#[test]
fn disagreements_are_local_to_each_property() {
    let warn = Options::new().unsupported(Unsupported::Warn);
    for face in [None, Some("font"), Some("font.ea")] {
        let mut normal = vec![
            ("size", "15pt"),
            ("bold", "false"),
            ("color", "#123456"),
            ("align", "right"),
        ];
        if let Some(face) = face {
            normal.push((face, "Arial"));
        }
        let source = private_style(&normal);
        for file in [&source, &replay(&source)] {
            for (name, value) in [
                ("DocDefaults.FontSize", "18pt"),
                ("docDefaults.BOLD", "true"),
                ("docDefaults.COLOR", "#111111"),
                ("docDefaults.Alignment", "center"),
            ] {
                let mut props = [(name, value), ("docDefaults.italic", "true")];
                for _ in 0..2 {
                    let cmd = set("/", &props);
                    let error = file.apply(&cmd).unwrap_err();
                    assert_eq!(
                        (error.code(), error.property_wire()),
                        (Code::UnsupportedProperty, Some(name))
                    );
                    let allowed = file.apply_with(&cmd, &warn).unwrap();
                    assert_eq!(allowed.value().warnings[0].property_wire(), Some(name));
                    check(allowed.file(), "/", "docDefaults.italic", "true");
                    check(allowed.file(), NORMAL, "size", "15pt");
                    check(allowed.file(), "/styles/Private", "size", "27pt");
                    props.reverse();
                }
            }
            for key in [
                "docDefaults.fontSize",
                "docDefaults.bold",
                "docDefaults.color",
                "docDefaults.alignment",
            ] {
                assert_eq!(read(file, "/", key), None);
            }
        }
    }
}

#[test]
fn staged_normal_size_cannot_replace_an_independent_default() {
    let file =
        open_bytes(include_bytes!("../../../../test-data/word/defaults/inherited.doc").to_vec())
            .unwrap();
    let normal = set(NORMAL, &[("size", "15pt")]);
    let change = set("/", &[("docDefaults.fontSize", "18pt")]);
    let e = file
        .batch(&[normal.clone(), change.clone()], BatchMode::Atomic)
        .unwrap_err();
    assert_eq!(e.item(), Some(1));
    let split = file.apply(normal).unwrap();
    for doc in [split.file(), &replay(split.file())] {
        assert_eq!(read(doc, "/", "docDefaults.fontSize"), None);
        assert_eq!(
            doc.apply(&change).unwrap_err().property_wire(),
            Some("docDefaults.fontSize")
        );
        check(doc, NORMAL, "size", "15pt");
        check(doc, "/styles/Independent", "size", "11pt");
        check(doc, "/", "docDefaults.color", "#112233");
    }
}

#[test]
fn paragraph_defaults_do_not_follow_a_different_root() {
    let initial = create(FileFormat::Doc).unwrap();
    let own = [
        ("name", "Special"),
        ("spaceBefore", "5pt"),
        ("spaceAfter", "6pt"),
        ("autoSpaceDE", "true"),
        ("autoSpaceDN", "true"),
        ("kinsoku", "true"),
        ("overflowPunct", "true"),
    ];
    let file = initial.apply(add(&own)).unwrap().into_file();
    for (key, value) in &own[1..] {
        let wire = if key.starts_with("space") {
            format!("docDefaults.{key}")
        } else {
            (*key).to_owned()
        };
        assert_eq!(read(&file, "/", &wire), None);
        let bad = file.apply(set("/", &[(&wire, value)])).unwrap_err();
        assert_eq!(
            (bad.code(), bad.property_wire()),
            (Code::UnsupportedProperty, Some(wire.as_str()))
        );
    }
    let shared = set("/", &[("docDefaults.alignment", "center")]);
    let changed = file.apply(&shared).unwrap();
    for doc in [changed.file(), &replay(changed.file())] {
        check(doc, "/", "docDefaults.alignment", "center");
        check(doc, "/styles/Special", "align", "center");
        check(doc, NORMAL, "align", "center");
        for (key, value) in &own[1..] {
            check(doc, "/styles/Special", key, value);
        }
    }
}

#[test]
fn all_paragraph_roots_must_agree_even_when_the_first_two_match() {
    let file = create(FileFormat::Doc).unwrap();
    let definitions = [
        set(NORMAL, &[("size", "12pt")]),
        add(&[("name", "First"), ("size", "12pt")]),
        add(&[("name", "Other"), ("size", "16pt")]),
    ];
    let changed = file
        .batch(&definitions, BatchMode::Atomic)
        .unwrap()
        .into_file();
    for doc in [&changed, &replay(&changed)] {
        assert_eq!(read(doc, "/", "docDefaults.fontSize"), None);
        let error = doc
            .apply(set("/", &[("docDefaults.fontSize", "18pt")]))
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        check(doc, NORMAL, "size", "12pt");
        check(doc, "/styles/First", "size", "12pt");
        check(doc, "/styles/Other", "size", "16pt");
    }
}

#[test]
fn direct_line_spacing_replays_when_roots_disagree() {
    let file =
        open_bytes(include_bytes!("../../../../test-data/word/defaults/override.doc").to_vec())
            .unwrap();
    let dump = file.dump().unwrap();
    assert!(
        !dump
            .warnings()
            .iter()
            .any(|w| w.property_wire() == Some("docDefaults.lineSpacing"))
    );
    let back = replay(&file);
    check(&back, NORMAL, "lineSpacing", "2x");
    check(&back, "/styles/Repeat", "lineSpacing", "1x");
    check(&back, "/styles/Explicit", "lineSpacing", "2x");
    let blank = create(FileFormat::Doc).unwrap();
    let simple = blank
        .apply(set("/", &[("docDefaults.lineSpacing", "1.5x")]))
        .unwrap();
    let dump = simple.file().dump().unwrap();
    assert!(
        !dump
            .warnings()
            .iter()
            .any(|w| w.property_wire() == Some("docDefaults.lineSpacing"))
    );
    check(
        &replay(simple.file()),
        "/",
        "docDefaults.lineSpacing",
        "1.5x",
    );
}

#[test]
fn equal_line_heights_replay_on_independent_roots() {
    let file = create(FileFormat::Doc)
        .unwrap()
        .batch(
            &[
                add(&[("name", "Standalone")]),
                set("/", &[("docDefaults.lineSpacing", "1.5x")]),
            ],
            BatchMode::Atomic,
        )
        .unwrap()
        .into_file();
    check(&file, "/", "docDefaults.lineSpacing", "1.5x");
    let dump = file.dump().unwrap();
    assert!(
        !dump
            .warnings()
            .iter()
            .any(|w| w.property_wire() == Some("docDefaults.lineSpacing"))
    );
    let back = replay(&file);
    check(&back, NORMAL, "lineSpacing", "1.5x");
    check(&back, "/styles/Standalone", "lineSpacing", "1.5x");
}

#[test]
fn an_omitted_character_group_does_not_hide_paragraph_defaults() {
    let mut bytes = create(FileFormat::Doc)
        .unwrap()
        .batch(
            &[
                set(NORMAL, &[("spaceAfter", "5pt")]),
                add(&[("name", "Short"), ("spaceAfter", "5pt")]),
            ],
            BatchMode::Atomic,
        )
        .unwrap()
        .file()
        .to_bytes()
        .unwrap();
    // Drop the empty final character UPX from the last LPStd and adjust
    // its two length fields, UPX count and the FIB stylesheet length.
    let at = bytes
        .windows(10)
        .rposition(|w| w == [34, 0, 0xfe, 0x0f, 0xf1, 0xff, 0xf2, 0, 34, 0])
        .unwrap();
    bytes[at] = 32;
    bytes[at + 6] = 0xf1;
    bytes[at + 8] = 32;
    let length = bytes.windows(2).position(|w| w == [0xec, 0xa5]).unwrap() + 166;
    let n = u32::from_le_bytes(bytes[length..length + 4].try_into().unwrap());
    bytes[length..length + 4].copy_from_slice(&(n - 2).to_le_bytes());
    let file = open_bytes(bytes).unwrap();
    check(&file, "/", "docDefaults.spaceAfter", "5pt");
    let after = file
        .apply(set("/", &[("docDefaults.spaceAfter", "6pt")]))
        .unwrap();
    check(after.file(), "/styles/Short", "spaceAfter", "6pt");
}
