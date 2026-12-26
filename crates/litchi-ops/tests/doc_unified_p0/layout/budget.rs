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
