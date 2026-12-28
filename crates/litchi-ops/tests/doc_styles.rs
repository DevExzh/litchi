//! Binary Word style edits, dependencies, replay and exact inversion.
#![cfg(feature = "doc")]

use litchi_core::FileFormat;
use litchi_ops::{
    BatchItem, BatchMode, Code, File, ItemResult, Props,
    batch::{Options, Unsupported},
    create, open_bytes,
};

fn set<'a>(path: &'a str, properties: &[(&'a str, &'a str)]) -> BatchItem<'a> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.into());
    item.props = Some(Props::from_wire(properties.iter().copied()));
    item
}
fn add<'a>(properties: &[(&'a str, &'a str)]) -> BatchItem<'a> {
    let mut item = BatchItem::new("add");
    item.parent = Some("/styles".into());
    item.kind = Some("style".into());
    item.props = Some(Props::from_wire(properties.iter().copied()));
    item
}
fn read(file: &File, path: &str, key: &str) -> Option<String> {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .map(|p| p.to_string())
}
fn check(file: &File, path: &str, key: &str, value: &str) {
    assert_eq!(
        read(file, path, key).as_deref(),
        Some(value),
        "{path} {key}"
    );
}
fn fixture() -> File {
    open_bytes(include_bytes!("../../../test-data/ole/doc/Lists.doc").to_vec()).unwrap()
}
const P: &str = "/styles/TitleText";
const C: &str = "/styles/Accent";
const NORMAL: &str = "/styles/Normal";
const HEADING: &str = "/styles/Heading1";

#[test]
fn style_references_resolve_in_the_batch_and_replay() {
    let file = create(FileFormat::Doc).unwrap();
    let items = [
        add(&[
            ("id", "TitleText"),
            ("name", "Title Text"),
            ("basedOn", "Normal"),
            ("align", "center"),
            ("size", "20pt"),
            ("keepNext", "true"),
        ]),
        add(&[
            ("name", "Accent"),
            ("type", "character"),
            ("linked", "TitleText"),
            ("italic", "true"),
        ]),
        set("/body/p[1]", &[("text", "Sample"), ("style", "TitleText")]),
        set(
            "/body/p[1]/r[1]",
            &[("rStyle", "Accent"), ("color", "336699")],
        ),
        set(P, &[("size", "18pt"), ("bold", "true")]),
    ];
    let result = file
        .batch(&items, BatchMode::Atomic)
        .unwrap_or_else(|e| panic!("{e} at {:?}", e.item()));
    let saved = open_bytes(result.file().to_bytes().unwrap()).unwrap();
    let dump = saved.dump().unwrap();
    let replay = file
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap_or_else(|e| panic!("{e} {:#?}", dump.items()));
    for doc in [&saved, replay.file()] {
        check(doc, P, "linked", "Accent");
        check(doc, C, "linked", "TitleText");
        check(doc, P, "basedOn", "Normal");
        check(doc, "/body/p[1]", "styleId", "TitleText");
        check(doc, "/body/p[1]", "align", "center");
        check(doc, "/body/p[1]/r[1]", "rStyle", "Accent");
        check(doc, "/body/p[1]/r[1]", "size", "18pt");
        check(doc, "/body/p[1]/r[1]", "italic", "true");
        check(doc, "/body/p[1]/r[1]", "color", "#336699");
    }
    assert_eq!(
        result
            .patch()
            .inverse()
            .apply(&saved)
            .unwrap()
            .to_bytes()
            .unwrap(),
        file.to_bytes().unwrap()
    );
}

#[test]
fn word_style_keeps_equal_operands_and_replaces_only_the_requested_properties() {
    let file = fixture();
    let original = file.to_bytes().unwrap();
    let equal = set(
        HEADING,
        &[
            ("name", "Heading 1"),
            ("bold", "true"),
            ("size", "14pt"),
            ("color", "#365F91"),
            ("basedOn", "Normal"),
            ("linked", "Heading1Char"),
            ("keepNext", "true"),
        ],
    );
    assert_eq!(
        file.apply(&equal).unwrap().file().to_bytes().unwrap(),
        original
    );
    let edit = set(
        HEADING,
        &[
            ("name", "Important"),
            ("font", "Arial"),
            ("italic", "true"),
            ("color", "FF0000"),
            ("leftIndent", "12pt"),
        ],
    );
    let result = file.apply(&edit).unwrap();
    let changed = open_bytes(result.file().to_bytes().unwrap()).unwrap();
    let (before, after) = (sheet(&file), sheet(&changed));
    assert_eq!(before.stshi_tail(), after.stshi_tail());
    for (i, slot) in before.styles().iter().enumerate() {
        if i != 1 {
            assert_eq!(slot, &after.styles()[i]);
        }
    }
    check(&changed, "/styles/Important", "name", "Important");
    check(&changed, "/styles/Important", "leftIndent", "12pt");
    check(&changed, "/styles/Important", "size", "14pt");
    check(&changed, "/styles/Heading1Char", "linked", "Important");
    check(&changed, "/styles/Heading1Char", "color", "#365F91");
    assert_eq!(
        result
            .patch()
            .inverse()
            .apply(&changed)
            .unwrap()
            .to_bytes()
            .unwrap(),
        original
    );
}

#[test]
fn assignments_use_the_last_staged_definition() {
    let file = create(FileFormat::Doc).unwrap();
    let a = [
        ("bold", "true"),
        ("italic", "true"),
        ("font", "Arial"),
        ("size", "12pt"),
        ("color", "FF0000"),
        ("underline", "double"),
        ("strike", "true"),
        ("caps", "true"),
        ("charSpacing", "1pt"),
        ("lang.latin", "en-US"),
        ("spaceBefore", "5pt"),
        ("spaceAfter", "1pt"),
        ("align", "right"),
        ("firstLineIndent", "2pt"),
        ("leftIndent", "7pt"),
        ("rightIndent", "9pt"),
        ("keepNext", "true"),
        ("keepLines", "true"),
        ("pageBreakBefore", "true"),
    ];
    let b = [
        ("bold", "false"),
        ("italic", "false"),
        ("font", "Calibri"),
        ("size", "11pt"),
        ("color", "000000"),
        ("underline", "single"),
        ("strike", "false"),
        ("caps", "false"),
        ("charSpacing", "2pt"),
        ("lang.latin", "fr-FR"),
        ("spaceBefore", "4pt"),
        ("spaceAfter", "2pt"),
        ("align", "center"),
        ("firstLineIndent", "3pt"),
        ("leftIndent", "8pt"),
        ("rightIndent", "10pt"),
        ("keepNext", "false"),
        ("keepLines", "false"),
        ("pageBreakBefore", "false"),
    ];
    let first = file.apply(set(NORMAL, &a)).unwrap().into_file();
    let saved = first.to_bytes().unwrap();
    assert_eq!(
        first
            .apply(set(NORMAL, &a))
            .unwrap()
            .file()
            .to_bytes()
            .unwrap(),
        saved
    );
    let result = first
        .batch(&[set(NORMAL, &b), set(NORMAL, &a)], BatchMode::Atomic)
        .unwrap();
    for (key, _) in a {
        assert_eq!(
            read(result.file(), NORMAL, key),
            read(&first, NORMAL, key),
            "{key}"
        );
    }
}

#[test]
fn invalid_and_unrepresentable_values_are_distinct() {
    let file = fixture();
    let warn = Options::new().unsupported(Unsupported::Warn);
    for (target, bad) in [
        (NORMAL, ("BasedOn", "Heading1")),
        (NORMAL, ("NeXt", "Heading1Char")),
        (HEADING, ("LiNkEd", "Normal")),
        (HEADING, ("NaMe", "Normal")),
        (HEADING, ("CoLoR", "accent1")),
        (HEADING, ("hIgHlIgHt", "yellow")),
        (HEADING, ("RtL", "true")),
        (HEADING, ("Font.asciiTheme", "majorAscii")),
        (HEADING, ("font.eaTheme", "majorEastAsia")),
        (HEADING, ("font.csTheme", "majorBidi")),
        (HEADING, ("font.hAnsiTheme", "majorHAnsi")),
        (HEADING, ("LINEspacing", "150x")),
        (HEADING, ("ShADing", "nil;auto;auto")),
        ("/styles/Heading1Char", ("BIDI", "true")),
        ("/styles/Heading1Char", ("SnapToGrid", "true")),
        ("/styles/Heading1Char", ("ALign", "center")),
    ] {
        for props in [[bad, ("italic", "true")], [("italic", "true"), bad]] {
            let item = set(target, &props);
            let err = file.apply(&item).unwrap_err();
            assert_eq!(err.code(), Code::UnsupportedProperty, "{err:?}");
            assert_eq!(err.property_wire(), Some(bad.0));
            let single = file.apply_with(&item, &warn).unwrap();
            assert_eq!(single.value().warnings[0].property_wire(), Some(bad.0));
            check(single.file(), target, "italic", "true");
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let batch = file.batch_with([&item], &warn.mode(mode)).unwrap();
                let ItemResult::Applied(result) = &batch.value()[0] else {
                    panic!("{bad:?}")
                };
                assert_eq!(result.warnings[0].property_wire(), Some(bad.0));
                check(batch.file(), target, "italic", "true");
            }
        }
    }
    let item = set(NORMAL, &[("bold", "true"), ("size", "0pt")]);
    assert_eq!(
        file.apply_with(&item, &warn).unwrap_err().code(),
        Code::InvalidValue
    );
    assert_eq!(
        file.batch_with([&item], &warn).unwrap_err().code(),
        Code::InvalidValue
    );
    let batch = file
        .batch_with([&item], &warn.mode(BatchMode::BestEffort))
        .unwrap();
    assert!(matches!(&batch.value()[0],ItemResult::Failed(e) if e.code()==Code::InvalidValue));
    assert_eq!(batch.file().to_bytes().unwrap(), file.to_bytes().unwrap());
}

#[test]
fn removing_a_style_leaves_a_hole_and_checks_references() {
    let file = create(FileFormat::Doc).unwrap();
    let items = [
        add(&[("name", "Temporary")]),
        add(&[("name", "Parent")]),
        add(&[("name", "Child"), ("basedOn", "Parent")]),
        set("/body/p[1]", &[("style", "Child"), ("text", "Saved")]),
    ];
    let doc = file
        .batch(&items, BatchMode::Atomic)
        .unwrap_or_else(|e| panic!("{e} at {:?}", e.item()))
        .into_file();
    assert!(doc.remove(NORMAL).is_err());
    assert!(
        doc.remove("/styles/Parent")
            .unwrap_err()
            .to_string()
            .contains("Child")
    );
    assert!(
        doc.remove("/styles/Child")
            .unwrap_err()
            .to_string()
            .contains("paragraph")
    );
    let smaller = doc.remove("/styles/Temporary").unwrap();
    assert!(smaller.get("/styles/Temporary").is_err());
    check(&smaller, "/body/p[1]", "styleId", "Child");
    check(&smaller, "/styles/Child", "basedOn", "Parent");
}

fn sheet(file: &File) -> litchi_doc::StyleSheet {
    let mut reader =
        litchi_doc::raw::Reader::from_reader(std::io::Cursor::new(file.to_bytes().unwrap()))
            .unwrap();
    reader.document().unwrap().stylesheet().unwrap().clone()
}

#[test]
fn a_revision_keeps_the_original_upx_and_author() {
    use litchi_doc::writer::{StyleDefinition, StyleRevision};
    let mut builder = litchi_doc::Builder::new();
    let id = builder
        .add_style(
            StyleDefinition::new(litchi_doc::StyleKind::Paragraph, "Revised").with_revision(
                StyleRevision::paragraph("Author", vec![5, 36, 1], vec![53, 8, 1]),
            ),
        )
        .unwrap();
    builder.add_paragraph("Text").unwrap();
    let mut cursor = std::io::Cursor::new(Vec::new());
    builder.build().unwrap().write_to(&mut cursor).unwrap();
    let file = open_bytes(cursor.into_inner()).unwrap();
    let before = sheet(&file);
    let changed = file
        .apply(set(
            "/styles/Revised",
            &[("bold", "false"), ("keepLines", "true")],
        ))
        .unwrap();
    let after = sheet(changed.file());
    let old = before.get(id).unwrap();
    let new = after.get(id).unwrap();
    assert!(old.revision.is_some());
    assert_eq!(old.revision, new.revision);
    assert_eq!(old.property_sets[2], new.property_sets[2]);
    assert_eq!(new.paragraph_sprms().unwrap(), [5, 36, 1]);
}

#[test]
fn duplicate_display_names_replay_by_id() {
    let input = include_bytes!("../../../test-data/ole/doc/duplicate-style-names.doc");
    let file = open_bytes(input.to_vec()).unwrap();
    let dump = file.dump().unwrap();
    let saved = create(FileFormat::Doc)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    check(
        saved.file(),
        "/styles/AbsatzStandardschriftart15",
        "type",
        "character",
    );
}

#[path = "doc_styles/dump.rs"]
mod dump;
#[path = "doc_styles/replay.rs"]
mod replay;

#[path = "doc_styles/defaults.rs"]
mod defaults;

#[path = "doc_styles/roots.rs"]
mod roots;

#[path = "doc_styles/settings.rs"]
mod settings;

#[path = "doc_styles/shading.rs"]
mod shading;
