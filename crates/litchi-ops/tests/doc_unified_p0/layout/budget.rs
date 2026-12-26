use super::{Builder, CharacterFormatting, ParagraphFormatting, built};
use litchi_ops::{BatchMode, create, open_bytes};

#[test]
fn optional_layout_never_displaces_body_commands() {
    let mut builder = Builder::new();
    for i in 0..5001 {
        builder
            .add_paragraph_with_format(
                "abcdefghijklmnopqrst",
                CharacterFormatting::default(),
                ParagraphFormatting {
                    left_indent_chars: Some((1 + i % 3) * 100),
                    ..Default::default()
                },
            )
            .unwrap();
    }
    let source = built(builder);
    let dump = source.dump().unwrap();
    assert!(dump.items().len() <= 10000);
    assert_eq!(
        dump.warnings()
            .iter()
            .filter(|e| e.to_string().contains("paragraph formatting"))
            .count(),
        1
    );
    let replay = create(litchi_core::FileFormat::Doc)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(replay.file().query("p").unwrap().count(), 5001);
}

#[test]
fn repeated_marks_share_commands_and_keep_the_header() {
    use litchi_doc::{CpRange, Package, body_text::CharacterValue};
    let mut builder = Builder::new();
    builder.set_odd_header("Target Header");
    for _ in 0..128 {
        builder.add_paragraph(&"a".repeat(8192)).unwrap();
    }
    let package = Package::from_bytes(&built(builder).to_bytes().unwrap()).unwrap();
    let mut edit = package.edit().unwrap();
    for i in 1..=128 {
        let at = i * 8193 - 1;
        edit.format_story_text(CpRange::new(at, at + 1).unwrap(), CharacterValue::Size(32))
            .unwrap();
    }
    let source = open_bytes(edit.commit().unwrap().package().to_bytes().unwrap()).unwrap();
    let dump = source.dump().unwrap();
    assert!(
        dump.items()
            .iter()
            .any(|i| i.kind.as_deref() == Some("header"))
    );
    assert!(dump.items().len() < 140);
    let replay = create(litchi_core::FileFormat::Doc)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(
        replay.file().query("p[markRPr.size=16pt]").unwrap().count(),
        128
    );
    assert_eq!(replay.file().query("header").unwrap().count(), 1);
}

#[test]
fn word_twip_values_survive_independently_of_optional_units() {
    let mut builder = Builder::new();
    builder
        .add_paragraph_with_format(
            "Alpha",
            CharacterFormatting::default(),
            ParagraphFormatting {
                left_indent: Some(400),
                left_indent_chars: Some(200),
                space_before: Some(360),
                space_before_lines: Some(150),
                ..Default::default()
            },
        )
        .unwrap();
    let back = super::replay(&built(builder));
    for (key, value) in [
        ("indent", "20pt"),
        ("spaceBefore", "18pt"),
        ("leftChars", "200"),
        ("spaceBeforeLines", "150"),
    ] {
        assert_eq!(
            crate::prop(&back, "/body/p[1]", key).as_deref(),
            Some(value),
            "{key}"
        );
    }
}

#[test]
fn deferred_layout_does_not_split_appended_sections() {
    use litchi_ops::{BatchItem, Props};
    let file = create(litchi_core::FileFormat::Doc)
        .unwrap()
        .set(
            "/body/p[1]",
            Props::from_wire([("text", "Alpha"), ("lineSpacing", "1.25x")]),
        )
        .unwrap();
    let source = file
        .batch(
            (0..4).map(|_| {
                let mut item = BatchItem::new("add");
                item.kind = Some("section".into());
                item.parent = Some("/body".into());
                item
            }),
            BatchMode::Atomic,
        )
        .unwrap();
    let dump = source.file().dump().unwrap();
    assert_eq!(dump.items().iter().filter(|i|i.kind.as_deref()==Some("section")&&i.parent.as_deref()==Some("/body")).count(),4);
    let back = super::replay(source.file());
    assert_eq!(back.query("section").unwrap().count(), 5);
}

#[test]
fn paragraph_units_precede_fields_and_notes_that_split_the_target() {
    for (source, path, key) in [
        (
            include_bytes!("../../../../../test-data/word/defaults/override.doc").as_slice(),
            "/body/p[1]",
            "lineSpacing",
        ),
        (
            include_bytes!("../../../../../test-data/govdocs1/doc/102760.doc").as_slice(),
            "/footer[1]/p[1]",
            "textAlignment",
        ),
    ] {
        let file = open_bytes(source.to_vec()).unwrap();
        let value = crate::prop(&file, path, key).unwrap();
        let dump = file.dump().unwrap();
        let back = create(litchi_core::FileFormat::Doc)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
        assert_eq!(crate::prop(back.file(), path, key), Some(value));
    }
}
