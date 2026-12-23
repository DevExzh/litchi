//! Native edits used when replaying DOC paragraph and run settings.

use litchi_core::Position;
use litchi_doc::body_text::{CharacterProperty, CharacterValue, ParagraphValue, TextTarget};
use litchi_doc::package::edit::ParagraphLayouts;
use litchi_doc::{Builder, Package};

fn document(n: usize) -> Package {
    let mut builder = Builder::new();
    for _ in 0..n {
        builder.add_paragraph("a🌷b").unwrap();
    }
    builder.build().unwrap()
}

#[test]
fn grouped_layouts_keep_each_page_write_and_undo() {
    let source = document(64);
    let mut reference = source.edit().unwrap();
    let mut grouped = ParagraphLayouts::new(source.edit().unwrap());
    for i in (0..64).map(|i| (i * 17) % 64) {
        let position = Position::new(i);
        let settings = [
            ParagraphValue::KeepNext(i % 2 == 0),
            ParagraphValue::SpaceBefore(120),
            ParagraphValue::SpaceAfter(200),
        ];
        reference.set_paragraph_values(position, &settings).unwrap();
        assert!(grouped.set(position, &settings).unwrap());
        assert!(!grouped.set(position, &settings).unwrap());
        if i == 19 {
            assert_eq!(
                grouped.edit_mut().unwrap().changes().unwrap().len(),
                reference.changes().unwrap().len()
            );
        }
    }
    let expected = reference.commit().unwrap();
    let (actual, patch) = grouped.finish().unwrap().commit().unwrap().into_parts();
    assert_eq!(patch.changes().len(), 64);
    assert_eq!(
        actual.to_bytes().unwrap(),
        expected.package().to_bytes().unwrap()
    );
    let undo = actual.apply(&patch.inverse()).unwrap();
    assert_eq!(
        undo.package().to_bytes().unwrap(),
        source.to_bytes().unwrap()
    );
}

/// A paragraph before an edited one ends at its own mark, also when it was
/// inserted since the last group of layouts.
#[test]
fn layouts_after_an_insertion_keep_the_preceding_paragraph_apart() {
    let source = document(60);
    let settings = |i: usize| {
        let value = u16::try_from(i).unwrap();
        [
            ParagraphValue::SpaceAfter(20 + value),
            ParagraphValue::SpaceBefore(value),
        ]
    };
    let insert = |edit: &mut litchi_doc::package::Edit<'_>| {
        edit.insert_paragraph(Position::new(1), "A").unwrap();
        edit.set_paragraph_bold(Position::new(1), true).unwrap();
        edit.insert_paragraph(Position::new(50), "B").unwrap();
    };
    let page_break = [ParagraphValue::PageBreakBefore(true)];
    let mut reference = source.edit().unwrap();
    let mut grouped = ParagraphLayouts::new(source.edit().unwrap());
    for i in 0..60 {
        let position = Position::new(i);
        reference
            .set_paragraph_values(position, &settings(i))
            .unwrap();
        grouped.set(position, &settings(i)).unwrap();
    }
    insert(&mut reference);
    insert(grouped.edit_mut().unwrap());
    reference
        .set_paragraph_values(Position::new(2), &page_break)
        .unwrap();
    grouped.set(Position::new(2), &page_break).unwrap();
    let expected = reference.commit().unwrap();
    let actual = grouped.finish().unwrap().commit().unwrap();
    assert_eq!(
        actual.package().to_bytes().unwrap(),
        expected.package().to_bytes().unwrap()
    );
}

/// The group accepts and writes what single assignments do, also where a
/// move left a paragraph that only the general writer can format.
#[test]
fn layouts_after_a_move_match_single_assignments() {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/office-interop/litchi-changed/noheadfoot-litchi.doc");
    let source = Package::from_bytes(&std::fs::read(path).unwrap()).unwrap();
    let first = [ParagraphValue::SpaceAfter(200)];
    let second = [
        ParagraphValue::KeepLines(false),
        ParagraphValue::OutlineLevel(3),
    ];
    let mut compared = 0;
    for (from, to) in (0..11).flat_map(|from| (0..11).map(move |to| (from, to))) {
        for at in 0..11 {
            let mut reference = source.edit().unwrap();
            let mut grouped = ParagraphLayouts::new(source.edit().unwrap());
            assert_eq!(
                reference
                    .set_paragraph_values(Position::new(9), &first)
                    .is_ok(),
                grouped.set(Position::new(9), &first).is_ok()
            );
            let (from, to) = (Position::new(from), Position::new(to));
            if reference.move_paragraph(from, to).is_err() {
                continue;
            }
            grouped
                .edit_mut()
                .unwrap()
                .move_paragraph(from, to)
                .unwrap();
            let at = Position::new(at);
            // Changes nothing unless the move put another paragraph there.
            assert_eq!(
                grouped.set(Position::new(9), &first).is_ok(),
                reference
                    .set_paragraph_values(Position::new(9), &first)
                    .is_ok()
            );
            let expected = reference.set_paragraph_values(at, &second);
            let actual = grouped.set(at, &second);
            assert_eq!(actual.is_ok(), expected.is_ok(), "{from:?} {to:?} {at:?}");
            let expected = reference.commit().unwrap();
            let actual = grouped.finish().unwrap().commit().unwrap();
            assert_eq!(
                actual.package().to_bytes().unwrap(),
                expected.package().to_bytes().unwrap(),
                "{from:?} {to:?} {at:?}"
            );
            compared += 1;
        }
    }
    assert!(compared > 100, "{compared}");
}

#[test]
fn run_edits_follow_utf16_boundaries_after_replacement_and_insert() {
    let source = document(4);
    let mut edit = source.edit().unwrap();
    let target = |i, start, end| TextTarget::BodySpan {
        paragraph: Position::new(i),
        start,
        end,
    };
    let size = CharacterValue::Size(32);
    edit.stage_character_value(target(2, 1, 3), size).unwrap();
    assert!(edit.stage_character_value(target(2, 2, 3), size).is_err());
    edit.stage_character_value(target(2, 1, 3), size).unwrap();
    assert_eq!(edit.changes().unwrap().len(), 1);
    edit.replace_paragraph(Position::new(0), "longer 🌹")
        .unwrap();
    edit.insert_paragraph(Position::new(1), "added").unwrap();
    edit.stage_character_value(target(1, 0, 5), CharacterValue::Kerning(4))
        .unwrap();
    edit.set_character_property(target(3, 1, 3), CharacterProperty::Bold, true)
        .unwrap();
    let (saved, patch) = edit.commit().unwrap().into_parts();
    let doc = saved.document();
    let p = doc.body_paragraph(Position::new(3)).unwrap().unwrap();
    let runs = p.runs().unwrap();
    assert_eq!(runs.len(), 3);
    assert_eq!(runs[1].text().unwrap(), "🌷");
    assert_eq!(runs[1].bold(), Some(true));
    assert_eq!(runs[1].font_size(), Some(32));
    for i in [0, 2] {
        assert_ne!(runs[i].bold(), Some(true));
        assert_ne!(runs[i].font_size(), Some(32));
    }
    let undo = saved.apply(&patch.inverse()).unwrap();
    assert_eq!(
        undo.package().to_bytes().unwrap(),
        source.to_bytes().unwrap()
    );
}
