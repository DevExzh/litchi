//! Paragraph structure (insert, remove, move), character-run spans and valued
//! character formatting through the primary DOC package transaction.

use litchi_core::Position;
use litchi_doc::body_text::{CharacterValue, Error as BodyError, Refusal, TextTarget};
use litchi_doc::writer::{CharacterFormatting, ParagraphFormatting};
use litchi_doc::{Builder, Package};
use std::io::Cursor;

fn build(paragraphs: &[&str]) -> Package {
    let mut builder = Builder::new();
    for text in paragraphs {
        builder.add_paragraph(text).unwrap();
    }
    builder.build().unwrap()
}

fn mixed_runs() -> Package {
    let mut builder = Builder::new();
    builder.add_paragraph("first").unwrap();
    builder
        .add_paragraph_runs(
            vec![
                (
                    "plain ".to_string(),
                    CharacterFormatting {
                        font_name: Some("Arial".to_string()),
                        ..CharacterFormatting::default()
                    },
                ),
                (
                    "bold".to_string(),
                    CharacterFormatting {
                        bold: Some(true),
                        font_name: Some("Courier New".to_string()),
                        ..CharacterFormatting::default()
                    },
                ),
                (
                    " tail".to_string(),
                    CharacterFormatting {
                        italic: Some(true),
                        font_name: Some("Arial".to_string()),
                        ..CharacterFormatting::default()
                    },
                ),
            ],
            ParagraphFormatting::default(),
        )
        .unwrap();
    builder.add_paragraph("last").unwrap();
    builder.build().unwrap()
}

/// Reopen the published bytes through the physical reader, so every
/// assertion reads the edited file, not the edit's own model.
fn reopen(package: &Package) -> litchi_doc::Document {
    let bytes = package.to_bytes().unwrap();
    let mut raw = litchi_doc::raw::Reader::from_reader(Cursor::new(bytes)).unwrap();
    raw.document().unwrap()
}

fn texts(package: &Package) -> Vec<String> {
    let document = reopen(package);
    let texts = document
        .body_paragraphs()
        .map(|text| text.unwrap().to_owned())
        .collect::<Vec<_>>();
    // The full semantic reader must agree with the body traversal.
    assert_eq!(document.body_paragraph_count().unwrap(), texts.len());
    document.paragraphs().unwrap();
    texts
}

fn commit(package: &Package, edit: impl FnOnce(&mut litchi_doc::Edit<'static>)) -> (Package, bool) {
    let mut transaction = package.edit().unwrap();
    edit(&mut transaction);
    let commit = transaction.commit().unwrap();
    let changed = commit.diagnostics().changed();
    (commit.into_package(), changed)
}

fn refusal(error: litchi_doc::package::edit::Error) -> Refusal {
    match error {
        litchi_doc::package::edit::Error::Body(BodyError::Refused(refusal)) => refusal,
        other => panic!("expected a refusal, got {other:?}"),
    }
}

#[test]
fn insert_paragraph_before_between_and_after() {
    let package = build(&["a", "b", "c"]);
    let (front, changed) = commit(&package, |edit| {
        edit.insert_paragraph(Position::new(0), "front").unwrap();
    });
    assert!(changed);
    assert_eq!(texts(&front), ["front", "a", "b", "c"]);

    let (middle, _) = commit(&package, |edit| {
        edit.insert_paragraph(Position::new(2), "middle").unwrap();
    });
    assert_eq!(texts(&middle), ["a", "b", "middle", "c"]);

    let (end, _) = commit(&package, |edit| {
        edit.insert_paragraph(Position::new(3), "end").unwrap();
        edit.insert_paragraph(Position::new(4), "").unwrap();
    });
    assert_eq!(texts(&end), ["a", "b", "c", "end", ""]);

    // The source snapshot is unchanged.
    assert_eq!(texts(&package), ["a", "b", "c"]);

    let mut edit = package.edit().unwrap();
    assert_eq!(
        refusal(edit.insert_paragraph(Position::new(5), "x").unwrap_err()),
        Refusal::ParagraphNotFound
    );
    assert_eq!(
        refusal(edit.insert_paragraph(Position::new(0), "a\rb").unwrap_err()),
        Refusal::ReplacementContainsStructuralContent
    );
}

#[test]
fn remove_paragraph_first_middle_last_and_sole() {
    let package = build(&["a", "b", "c"]);
    let (removed, _) = commit(&package, |edit| {
        edit.remove_paragraph(Position::new(1)).unwrap();
    });
    assert_eq!(texts(&removed), ["a", "c"]);
    let (removed, _) = commit(&package, |edit| {
        edit.remove_paragraph(Position::new(0)).unwrap();
        edit.remove_paragraph(Position::new(1)).unwrap();
    });
    assert_eq!(texts(&removed), ["b"]);
    let mut edit = removed.edit().unwrap();
    assert_eq!(
        refusal(edit.remove_paragraph(Position::new(0)).unwrap_err()),
        Refusal::SoleParagraph
    );
    assert_eq!(
        refusal(edit.remove_paragraph(Position::new(1)).unwrap_err()),
        Refusal::ParagraphNotFound
    );
}

#[test]
fn move_paragraph_keeps_runs_and_formatting() {
    let package = mixed_runs();
    let (moved, changed) = commit(&package, |edit| {
        edit.move_paragraph(Position::new(1), Position::new(2))
            .unwrap();
    });
    assert!(changed);
    assert_eq!(texts(&moved), ["first", "last", "plain bold tail"]);
    let document = reopen(&moved);
    let paragraph = document.body_paragraph(Position::new(2)).unwrap().unwrap();
    let runs = paragraph.runs().unwrap();
    let shape = runs
        .iter()
        .map(|run| {
            (
                run.text().unwrap().to_owned(),
                run.bold(),
                run.italic(),
                run.font_index()
                    .and_then(|ftc| document.font_name(ftc).unwrap().map(str::to_owned)),
            )
        })
        .collect::<Vec<_>>();
    assert_eq!(
        shape,
        [
            ("plain ".to_owned(), None, None, Some("Arial".to_owned())),
            (
                "bold".to_owned(),
                Some(true),
                None,
                Some("Courier New".to_owned())
            ),
            (
                " tail".to_owned(),
                None,
                Some(true),
                Some("Arial".to_owned())
            ),
        ]
    );

    let (front, _) = commit(&package, |edit| {
        edit.move_paragraph(Position::new(2), Position::new(0))
            .unwrap();
    });
    assert_eq!(texts(&front), ["last", "first", "plain bold tail"]);

    // A move to the same place is an exact no-op.
    let (same, changed) = commit(&package, |edit| {
        edit.move_paragraph(Position::new(1), Position::new(1))
            .unwrap();
    });
    assert!(!changed);
    assert_eq!(same.to_bytes().unwrap(), package.to_bytes().unwrap());
}

#[test]
fn span_targets_replace_one_run_and_format_it() {
    let package = mixed_runs();
    // "plain " is 0..6, "bold" 6..10, " tail" 10..15 of paragraph 1.
    let bold = TextTarget::BodySpan {
        paragraph: Position::new(1),
        start: 6,
        end: 10,
    };
    let (edited, _) = commit(&package, |edit| {
        edit.set_character_value(bold, CharacterValue::Size(36))
            .unwrap();
        edit.set_character_value(bold, CharacterValue::Color(Some([255, 0, 0])))
            .unwrap();
        edit.set_character_value(bold, CharacterValue::Font("Arial"))
            .unwrap();
        edit.replace_text(bold, "BOLDER").unwrap();
    });
    assert_eq!(texts(&edited), ["first", "plain BOLDER tail", "last"]);
    let document = reopen(&edited);
    let paragraph = document.body_paragraph(Position::new(1)).unwrap().unwrap();
    let runs = paragraph.runs().unwrap();
    let target = runs
        .iter()
        .find(|run| run.text().unwrap() == "BOLDER")
        .expect("the replaced run");
    assert_eq!(target.font_size(), Some(36));
    assert_eq!(target.color(), Some((255, 0, 0)));
    assert_eq!(target.bold(), Some(true));
    assert_eq!(
        document.font_name(target.font_index().unwrap()).unwrap(),
        Some("Arial")
    );
    let tail = runs
        .iter()
        .find(|run| run.text().unwrap() == " tail")
        .unwrap();
    assert_eq!(tail.font_size(), None);
    assert_eq!(tail.color(), None);

    // Setting the value already carried is an exact no-op.
    let (again, changed) = commit(&edited, |edit| {
        let bolder = TextTarget::BodySpan {
            paragraph: Position::new(1),
            start: 6,
            end: 12,
        };
        edit.set_character_value(bolder, CharacterValue::Size(36))
            .unwrap();
        edit.set_character_value(bolder, CharacterValue::Color(Some([255, 0, 0])))
            .unwrap();
    });
    assert!(!changed);
    assert_eq!(again.to_bytes().unwrap(), edited.to_bytes().unwrap());
}

#[test]
fn valued_formatting_refusals_are_typed() {
    let package = mixed_runs();
    let mut edit = package.edit().unwrap();
    let whole = TextTarget::body_paragraph(Position::new(0));
    assert_eq!(
        refusal(
            edit.set_character_value(whole, CharacterValue::Font("No Such Font"))
                .unwrap_err()
        ),
        Refusal::FontNotFound
    );
    assert_eq!(
        refusal(
            edit.set_character_value(whole, CharacterValue::Size(1))
                .unwrap_err()
        ),
        Refusal::InvalidFontSize
    );
    let split = TextTarget::BodySpan {
        paragraph: Position::new(1),
        start: 4,
        end: 99,
    };
    assert_eq!(
        refusal(edit.replace_text(split, "x").unwrap_err()),
        Refusal::TargetNotFound
    );
    // A whole-paragraph color over runs that agree on it (none) is admitted.
    let mixed = TextTarget::body_paragraph(Position::new(1));
    edit.set_character_value(mixed, CharacterValue::Color(Some([1, 2, 3])))
        .unwrap();
    let package = edit.commit().unwrap().into_package();
    let document = reopen(&package);
    let paragraph = document.body_paragraph(Position::new(1)).unwrap().unwrap();
    for run in paragraph.runs().unwrap() {
        assert_eq!(run.color(), Some((1, 2, 3)));
    }
    // Clearing the direct color returns the text to automatic.
    let (cleared, changed) = commit(&package, |edit| {
        edit.set_character_value(mixed, CharacterValue::Color(None))
            .unwrap();
    });
    assert!(changed);
    let document = reopen(&cleared);
    let paragraph = document.body_paragraph(Position::new(1)).unwrap().unwrap();
    for run in paragraph.runs().unwrap() {
        assert_eq!(run.color(), None);
    }
}

#[test]
fn structural_patches_invert_exactly() {
    let package = build(&["a", "b", "c"]);
    let mut edit = package.edit().unwrap();
    edit.insert_paragraph(Position::new(1), "x").unwrap();
    edit.move_paragraph(Position::new(0), Position::new(3))
        .unwrap();
    edit.remove_paragraph(Position::new(1)).unwrap();
    let (after, patch) = edit.commit().unwrap().into_parts();
    assert_eq!(texts(&after), ["x", "c", "a"]);
    assert_eq!(patch.changes().len(), 3);
    let restored = after.apply(&patch.inverse()).unwrap();
    assert_eq!(
        restored.package().to_bytes().unwrap(),
        package.to_bytes().unwrap()
    );
    // The durable envelope refuses the structural vocabulary explicitly.
    assert!(
        patch
            .to_durable(litchi_core::PatchLimits::new(
                litchi_core::BlobLimits::new(0, 0, 0),
                128 * 1024,
                16,
                8,
                16 * 1024,
                64 * 1024,
            ))
            .is_err()
    );
}

type Operation = dyn Fn(&mut litchi_doc::Edit<'static>) -> litchi_doc::package::edit::Result<()>;

/// Over the DOC corpus: every admitted structural edit publishes a document
/// whose body reads back as expected, and every refusal is typed.
#[test]
fn corpus_structural_edits_read_back_or_refuse_typed() {
    let directory =
        std::path::PathBuf::from(env!("CARGO_MANIFEST_DIR")).join("../../test-data/ole/doc");
    let mut names = std::fs::read_dir(&directory)
        .unwrap()
        .map(|entry| entry.unwrap().file_name().into_string().unwrap())
        .filter(|name| name.ends_with(".doc"))
        .collect::<Vec<_>>();
    names.sort();
    let (mut admitted, mut refused) = (0usize, 0usize);
    for name in names {
        let Ok(package) = Package::open(directory.join(&name)) else {
            continue;
        };
        if package.edit().is_err() {
            continue;
        }
        let before = texts(&package);
        if before.len() < 2 {
            continue;
        }
        let last = before.len() - 1;
        let cases: [(&str, Box<Operation>, Vec<String>); 3] = [
            (
                "insert",
                Box::new(|edit| edit.insert_paragraph(Position::new(0), "inserted")),
                std::iter::once("inserted".to_owned())
                    .chain(before.iter().cloned())
                    .collect(),
            ),
            (
                "remove",
                Box::new(|edit| edit.remove_paragraph(Position::new(0))),
                before[1..].to_vec(),
            ),
            (
                "move",
                Box::new(move |edit| edit.move_paragraph(Position::new(0), Position::new(last))),
                before[1..]
                    .iter()
                    .cloned()
                    .chain(std::iter::once(before[0].clone()))
                    .collect(),
            ),
        ];
        for (label, operation, expected) in cases {
            let mut edit = package.edit().unwrap();
            match operation(&mut edit) {
                Ok(()) => {
                    let published = edit.commit().unwrap().into_package();
                    assert_eq!(texts(&published), expected, "{name} {label}");
                    admitted += 1;
                },
                Err(litchi_doc::package::edit::Error::Body(BodyError::Refused(_))) => {
                    refused += 1;
                },
                Err(other) => panic!("{name} {label}: untyped failure {other:?}"),
            }
        }
    }
    assert!(admitted > 20, "too few corpus edits admitted: {admitted}");
    eprintln!("corpus structural edits: {admitted} admitted, {refused} refused");
}

#[test]
fn effects_preserve_run_boundaries_and_reject_conflicting_or_mixed_targets() {
    use litchi_doc::body_text::CharacterEffect;
    use litchi_doc::parts::chp::HighlightColor;

    let original = mixed_runs();
    let run = |start, end| TextTarget::BodySpan {
        paragraph: Position::new(1),
        start,
        end,
    };
    let strike = CharacterValue::Effect(CharacterEffect::Strike, true);
    let highlight = CharacterValue::Highlight(HighlightColor::Yellow);
    let (edited, changed) = commit(&original, |edit| {
        assert_eq!(
            refusal(edit.set_character_value(run(0, 10), strike).unwrap_err()),
            Refusal::FormattingDependency
        );
        edit.stage_character_value(run(6, 10), strike).unwrap();
        edit.stage_character_value(run(6, 10), highlight).unwrap();
        assert_eq!(
            refusal(
                edit.set_character_value(
                    run(6, 10),
                    CharacterValue::Effect(CharacterEffect::DoubleStrike, true)
                )
                .unwrap_err()
            ),
            Refusal::FormattingDependency
        );
    });
    assert!(changed);
    let paragraph = reopen(&edited)
        .body_paragraph(Position::new(1))
        .unwrap()
        .unwrap();
    let runs = paragraph.runs().unwrap();
    assert_eq!(runs.len(), 3);
    assert_eq!(runs[1].strikethrough(), Some(true));
    assert_eq!(runs[1].properties().highlight, Some(HighlightColor::Yellow));
    assert_eq!(runs[1].bold(), Some(true));
    for run in [&runs[0], &runs[2]] {
        assert_eq!(run.properties().highlight, None);
        assert_eq!(run.strikethrough(), None);
    }
    let (same, changed) = commit(&edited, |edit| {
        edit.set_character_value(run(6, 10), highlight).unwrap();
        edit.set_character_value(run(6, 10), strike).unwrap();
    });
    assert!(!changed);
    assert_eq!(same.to_bytes().unwrap(), edited.to_bytes().unwrap());
}

#[test]
fn effects_refuse_the_interior_of_a_field_even_without_delimiters_in_the_span() {
    let mut builder = Builder::new();
    builder
        .add_hyperlink(
            "Visit",
            "https://example.invalid",
            ParagraphFormatting::default(),
        )
        .unwrap();
    let source = builder.build().unwrap();
    let displayed = source
        .document()
        .body_paragraph_text(Position::new(0))
        .unwrap()
        .unwrap()
        .to_owned();
    let offset = u32::try_from(displayed.find("Visit").unwrap()).unwrap();
    let target = TextTarget::BodySpan {
        paragraph: Position::new(0),
        start: offset,
        end: offset + 5,
    };
    let mut edit = source.edit().unwrap();
    let error = edit
        .set_character_value(
            target,
            CharacterValue::Effect(litchi_doc::body_text::CharacterEffect::Caps, true),
        )
        .unwrap_err();
    assert_eq!(refusal(error), Refusal::ComplexField);
    assert!(!edit.commit().unwrap().diagnostics().changed());
}

/// Point the first run at a private modifier group in the FKP's free space.
fn effect_document(group: &[u8], style: Option<u8>) -> Package {
    let mut bytes = include_bytes!("../../../test-data/ole/doc/NoHeadFoot.doc").to_vec();
    assert_eq!(bytes[3092], 252);
    bytes[3092] = 64;
    bytes[3200] = u8::try_from(group.len()).unwrap();
    bytes[3201..][..group.len()].copy_from_slice(group);
    if let Some(op) = style {
        // Give Normal an enabled effect in place of the font modifiers.
        bytes[9888..9900].copy_from_slice(&[op, 8, 1, 0x35, 8, 0, 0x36, 8, 0, 0x39, 8, 0]);
    }
    Package::from_bytes(&bytes).unwrap()
}

#[test]
fn run_effects_use_the_style_baseline_and_never_strip_history() {
    use litchi_doc::body_text::CharacterEffect as E;
    let target = TextTarget::BodySpan {
        paragraph: Position::new(0),
        start: 0,
        end: 5,
    };
    let apply = |package: &Package, effect: E, enabled| {
        let mut edit = package.edit().unwrap();
        edit.set_character_value(target, CharacterValue::Effect(effect, enabled))?;
        edit.commit()
    };
    for (op, effect) in [(0x3b, E::Caps), (0x58, E::Emboss), (0x54, E::Imprint)] {
        for (group, style) in [
            (vec![op, 8, 1, op, 8, 0x80], None),
            (vec![op, 8, 0x81], Some(op)),
        ] {
            let package = effect_document(&group, style);
            let commit = apply(&package, effect, true).unwrap();
            assert!(commit.diagnostics().changed());
            let doc = reopen(commit.package());
            let runs = doc
                .body_paragraph(Position::new(0))
                .unwrap()
                .unwrap()
                .runs()
                .unwrap();
            assert_eq!(effect.value(runs[0].properties()), Some(true));
            let same = apply(commit.package(), effect, true).unwrap();
            assert!(!same.diagnostics().changed());
        }
    }
    for group in [
        &[0x0c, 0x2a, 7, 0x33, 0x2a, 0][..],
        &[0x37, 8, 1, 0x47, 0xca, 3, 0x37, 8, 1],
        &[0x3b, 8, 1, 0x83, 0x2a, 1],
        &[0x3b, 8, 1, 0x83, 0x2a, 1, 0x3b, 8, 0],
        &[0x01, 8, 1, 0x01, 8, 0x81],
        &[0x00, 8, 1, 0x00, 8, 0x81],
        &[0x3b, 8, 0x82],
    ] {
        let package = effect_document(group, None);
        for enabled in [false, true] {
            assert!(matches!(
                refusal(apply(&package, E::Caps, enabled).unwrap_err()),
                Refusal::FormattingDependency | Refusal::TrackedText
            ));
        }
    }
    let full = effect_document(&[0x35, 8, 0].repeat(85), None);
    assert_eq!(
        refusal(apply(&full, E::Caps, true).unwrap_err()),
        Refusal::CharacterFormattingCapacity
    );
    let fits = effect_document(&[0x35, 8, 0].repeat(84), None);
    assert!(apply(&fits, E::Caps, true).unwrap().diagnostics().changed());
}

#[test]
fn run_effects_cannot_borrow_a_style_across_a_section_break() {
    use litchi_doc::body_text::CharacterEffect;
    use litchi_doc::writer::StyleDefinition;
    let mut builder = Builder::new();
    let outline = builder
        .add_style(
            StyleDefinition::new(litchi_doc::StyleKind::Paragraph, "Outlined")
                .with_base_style(0)
                .with_property_sets(vec![vec![], vec![0x38, 8, 1]]),
        )
        .unwrap();
    builder
        .add_paragraph_with_format(
            "alpha",
            CharacterFormatting::default(),
            ParagraphFormatting {
                style_index: Some(outline),
                ..Default::default()
            },
        )
        .unwrap();
    builder.add_section_break_at_cp(6).unwrap();
    builder.add_paragraph("beta").unwrap();
    let package = builder.build().unwrap();
    let mut edit = package.edit().unwrap();
    let target = TextTarget::BodySpan {
        paragraph: Position::new(0),
        start: 0,
        end: 5,
    };
    for (effect, enabled) in [
        (CharacterEffect::Outline, false),
        (CharacterEffect::Outline, true),
        (CharacterEffect::Emboss, true),
    ] {
        let error = edit
            .set_character_value(target, CharacterValue::Effect(effect, enabled))
            .unwrap_err();
        assert_eq!(refusal(error), Refusal::FormattingDependency);
    }
    assert!(!edit.commit().unwrap().diagnostics().changed());
}

#[test]
fn a_character_style_switch_replaces_the_toggle_baseline() {
    use litchi_doc::body_text::CharacterEffect;
    // Style 15 in NoHeadFoot is a character style. Replace its bold
    // modifier with caps, then select it and invert its caps setting.
    let mut bytes = effect_document(&[0x30, 0x4a, 15, 0, 0x3b, 8, 0x81], None)
        .to_bytes()
        .unwrap();
    assert_eq!(bytes[10288..10291], [0x35, 8, 1]);
    bytes[10288] = 0x3b;
    let source = Package::from_bytes(&bytes).unwrap();
    let target = TextTarget::BodySpan {
        paragraph: Position::new(0),
        start: 0,
        end: 5,
    };
    let (same, changed) = commit(&source, |edit| {
        edit.set_character_value(target, CharacterValue::Effect(CharacterEffect::Caps, false))
            .unwrap();
    });
    assert!(!changed);
    assert_eq!(same.to_bytes().unwrap(), bytes);
    let (changed, _) = commit(&source, |edit| {
        edit.set_character_value(target, CharacterValue::Effect(CharacterEffect::Caps, true))
            .unwrap();
    });
    let paragraph = reopen(&changed)
        .body_paragraph(Position::new(0))
        .unwrap()
        .unwrap();
    let runs = paragraph.runs().unwrap();
    assert_eq!(runs[0].all_caps(), Some(true));
    assert_eq!(runs[0].properties().style_index, Some(15));
}

#[test]
fn explicit_off_survives_paragraph_style_changes_and_later_switches_are_checked() {
    use litchi_doc::body_text::CharacterEffect;
    let paragraph = Position::new(0);
    let target = TextTarget::BodySpan {
        paragraph,
        start: 0,
        end: 76,
    };
    let off = CharacterValue::Effect(CharacterEffect::Caps, false);
    for group in [
        &[0x3b, 8, 0x80][..],
        &[0x3b, 8, 1, 0x30, 0x4a, 10, 0],
        &[0x3b, 8, 0, 0x30, 0x4a, 10, 0],
        &[0x3b, 8, 0],
    ] {
        let mut bytes = effect_document(group, None).to_bytes().unwrap();
        // Replace Heading 1's bold toggle with caps on.
        assert_eq!(&bytes[9978..9981], &[0x35, 8, 0x81]);
        bytes[9978..9981].copy_from_slice(&[0x3b, 8, 1]);
        let package = Package::from_bytes(&bytes).unwrap();
        let mut edit = package.edit().unwrap();
        edit.stage_explicit_run_effect(target, off).unwrap();
        assert_eq!(
            edit.changes().unwrap().len(),
            usize::from(group != [0x3b, 8, 0])
        );
        edit.set_paragraph_style(paragraph, 1).unwrap();
        let saved = edit.commit().unwrap();
        let doc = reopen(saved.package());
        let p = doc.body_paragraph(paragraph).unwrap().unwrap();
        assert_eq!(p.runs().unwrap()[0].all_caps(), Some(false));

        // A character style selected later masks even a literal off.
        // The earlier request must still be verified if it changed no bytes.
        let mut edit = saved.package().edit().unwrap();
        edit.stage_explicit_run_effect(target, off).unwrap();
        assert_eq!(edit.changes().unwrap().len(), 0);
        edit.set_character_value(target, CharacterValue::Style(15))
            .unwrap();
        assert_eq!(
            refusal(edit.commit().unwrap_err()),
            Refusal::FormattingDependency
        );
    }
}

#[test]
fn relative_character_style_effects_cannot_be_overridden_reliably() {
    use litchi_doc::body_text::CharacterEffect as E;
    for (opcode, effect) in [
        (0x58, E::Emboss),
        (0x54, E::Imprint),
        (0x3b, E::Caps),
        (0x37, E::Strike),
    ] {
        for relative in [0x80, 0x81] {
            let mut bytes = effect_document(&[0x30, 0x4a, 15, 0, opcode, 8, 0x81], None)
                .to_bytes()
                .unwrap();
            bytes[10288..10291].copy_from_slice(&[opcode, 8, relative]);
            let package = Package::from_bytes(&bytes).unwrap();
            let target = TextTarget::BodySpan {
                paragraph: Position::new(0),
                start: 0,
                end: 76,
            };
            let mut edit = package.edit().unwrap();
            for enabled in [false, true] {
                let error = edit
                    .set_character_value(target, CharacterValue::Effect(effect, enabled))
                    .unwrap_err();
                assert_eq!(refusal(error), Refusal::FormattingDependency);
            }
            assert!(!edit.commit().unwrap().diagnostics().changed());
        }
    }
}

fn span(paragraph: usize, start: u32, end: u32) -> TextTarget {
    TextTarget::BodySpan {
        paragraph: Position::new(paragraph),
        start,
        end,
    }
}

#[test]
fn pending_effects_follow_the_original_text_through_structure_and_run_changes() {
    use litchi_doc::body_text::{CharacterEffect as E, CharacterProperty};
    use litchi_doc::writer::StyleDefinition;

    #[derive(Debug, Clone, Copy)]
    enum Change {
        Move,
        Insert,
        Remove,
        Prefix,
        ParagraphText,
        Split,
        Merge,
    }

    for (effect, opcode) in [
        (E::Caps, 0x083bu16),
        (E::SmallCaps, 0x083a),
        (E::Strike, 0x0837),
        (E::DoubleStrike, 0x2a53),
        (E::Outline, 0x0838),
        (E::Shadow, 0x0839),
        (E::Vanish, 0x083c),
    ] {
        let mut builder = Builder::new();
        let [lo, hi] = opcode.to_le_bytes();
        let enabled = builder
            .add_style(
                StyleDefinition::new(litchi_doc::StyleKind::Character, "Enabled")
                    .with_base_style(10)
                    .with_property_sets(vec![vec![lo, hi, 1]]),
            )
            .unwrap();
        for text in ["first", "alpha", "bravo", "omega"] {
            builder.add_paragraph(text).unwrap();
        }
        let off = CharacterValue::Effect(effect, false);
        let (source, _) = commit(&builder.build().unwrap(), |edit| {
            for i in 0..4 {
                edit.stage_explicit_run_effect(span(i, 0, 5), off).unwrap();
            }
        });
        for change in [
            Change::Move,
            Change::Insert,
            Change::Remove,
            Change::Prefix,
            Change::ParagraphText,
            Change::Split,
            Change::Merge,
        ] {
            let prefix = matches!(change, Change::Prefix | Change::ParagraphText);
            let target = span(1, u32::from(prefix), 5);
            for conflict in [false, true] {
                let mut edit = source.edit().unwrap();
                edit.stage_explicit_run_effect(target, off).unwrap();
                assert_eq!(edit.changes().unwrap().len(), 0);
                if conflict {
                    let affected = if matches!(change, Change::Split) {
                        span(1, 2, 5)
                    } else {
                        target
                    };
                    edit.set_character_value(affected, CharacterValue::Style(enabled))
                        .unwrap();
                }
                let position = match change {
                    Change::Move => {
                        edit.move_paragraph(Position::new(1), Position::new(2))
                            .unwrap();
                        2
                    },
                    Change::Insert => {
                        edit.insert_paragraph(Position::new(0), "added").unwrap();
                        2
                    },
                    Change::Remove => {
                        edit.remove_paragraph(Position::new(0)).unwrap();
                        0
                    },
                    Change::Prefix => {
                        edit.replace_text(span(1, 0, 1), "prefix😀").unwrap();
                        1
                    },
                    Change::ParagraphText => {
                        edit.replace_paragraph(Position::new(1), "prefix😀lpha")
                            .unwrap();
                        1
                    },
                    Change::Split | Change::Merge => {
                        edit.set_character_property(span(1, 2, 5), CharacterProperty::Bold, true)
                            .unwrap();
                        if matches!(change, Change::Merge) {
                            edit.set_character_property(
                                span(1, 0, 2),
                                CharacterProperty::Bold,
                                true,
                            )
                            .unwrap();
                        }
                        1
                    },
                };
                if position != 1 || prefix {
                    // The same coordinates now name unrelated text.
                    edit.stage_explicit_run_effect(target, CharacterValue::Effect(effect, true))
                        .unwrap();
                }
                let result = edit.commit();
                if conflict {
                    assert_eq!(
                        refusal(result.unwrap_err()),
                        Refusal::FormattingDependency,
                        "{effect:?} {change:?}"
                    );
                    continue;
                }
                let saved = result.unwrap_or_else(|e| panic!("{effect:?} {change:?} {e:?}"));
                let doc = reopen(saved.package());
                let p = doc
                    .body_paragraph(Position::new(position))
                    .unwrap()
                    .unwrap();
                let runs = p.runs().unwrap();
                let mut checked = String::new();
                for run in &runs {
                    if effect.value(run.properties()) == Some(false) {
                        checked.push_str(run.text().unwrap());
                    }
                }
                if prefix {
                    assert!(checked.ends_with("lpha"));
                } else {
                    assert_eq!(checked, "alpha");
                }
                if matches!(change, Change::Split) {
                    assert_eq!(runs.len(), 2);
                    assert_eq!(runs[1].bold(), Some(true));
                } else if matches!(change, Change::Merge) {
                    assert_eq!(runs.len(), 1);
                    assert_eq!(runs[0].bold(), Some(true));
                }
            }
        }
    }
}

#[test]
fn an_overlapping_replacement_cannot_reuse_an_effect_request() {
    use litchi_doc::body_text::CharacterEffect;
    let source = build(&["alpha", "other"]);
    let mut edit = source.edit().unwrap();
    let target = span(0, 0, 5);
    edit.stage_explicit_run_effect(target, CharacterValue::Effect(CharacterEffect::Caps, false))
        .unwrap();
    edit.replace_text(target, "bravo").unwrap();
    assert_eq!(
        refusal(edit.commit().unwrap_err()),
        Refusal::FormattingDependency
    );
}

#[test]
fn equal_effect_requests_allow_unrelated_splits_in_both_replay_modes() {
    use litchi_doc::body_text::{CharacterEffect as E, CharacterProperty};

    let text = build(&["ab😀cd"]);
    let whole = span(0, 0, 6);
    for effect in [
        E::Caps,
        E::SmallCaps,
        E::Strike,
        E::DoubleStrike,
        E::Outline,
        E::Shadow,
        E::Vanish,
    ] {
        for enabled in [false, true] {
            let value = CharacterValue::Effect(effect, enabled);
            let (source, _) = commit(&text, |edit| {
                edit.stage_explicit_run_effect(whole, value).unwrap();
            });
            let split = |edit: &mut litchi_doc::Edit<'static>| {
                edit.set_character_property(span(0, 4, 6), CharacterProperty::Bold, true)
                    .unwrap();
            };
            let (expected, _) = commit(&source, split);
            for explicit in [false, true] {
                let (result, _) = commit(&source, |edit| {
                    if explicit {
                        edit.stage_explicit_run_effect(whole, value).unwrap();
                    } else {
                        edit.stage_character_value(whole, value).unwrap();
                    }
                    assert_eq!(edit.changes().unwrap().len(), 0);
                    split(edit);
                });
                assert_eq!(result.to_bytes().unwrap(), expected.to_bytes().unwrap());
            }
        }
    }
}

#[test]
fn effect_ranges_follow_field_insertions_and_removals_in_the_same_paragraph() {
    use litchi_doc::body_text::{CharacterEffect, HyperlinkInsert};

    let source = build(&["lead tail"]);
    let effect = CharacterValue::Effect(CharacterEffect::Caps, true);
    let first = Position::new(0);
    let (linked, _) = commit(&source, |edit| {
        edit.stage_character_value(span(0, 5, 9), effect).unwrap();
        edit.insert_hyperlink(
            first,
            0,
            &HyperlinkInsert {
                instruction: r#"HYPERLINK "https://example.invalid""#.to_owned(),
                text: "link 😀".to_owned(),
            },
        )
        .unwrap();
    });
    let doc = reopen(&linked);
    let end = u32::try_from(
        doc.body_paragraph_text(first)
            .unwrap()
            .unwrap()
            .encode_utf16()
            .count(),
    )
    .unwrap();
    let (removed, _) = commit(&linked, |edit| {
        edit.stage_character_value(span(0, end - 4, end), effect)
            .unwrap();
        edit.remove_field(0).unwrap();
    });
    let p = reopen(&removed).body_paragraph(first).unwrap().unwrap();
    let runs = p.runs().unwrap();
    assert_eq!(runs.len(), 2);
    assert_eq!(runs[0].text().unwrap(), "lead ");
    assert_eq!(runs[1].text().unwrap(), "tail");
    assert_eq!(runs[1].all_caps(), Some(true));
}

#[test]
fn layout_writes_word_97_operands_before_logical_settings() {
    use litchi_doc::body_text::{ChangeRef, ParagraphValue as P};
    use litchi_doc::parts::pap::Justification;

    let source = build(&["first", "last"]);
    let mut edit = source.edit().unwrap();
    let settings = [
        P::Alignment(Justification::Center),
        P::LeftIndent(360),
        P::RightIndent(60),
        P::FirstLineIndent(-120),
    ];
    edit.set_paragraph_values(Position::new(0), &settings)
        .unwrap();
    let commit = edit.commit().unwrap();
    let ChangeRef::ParagraphLayout { after, .. } = commit.patch().changes().next().unwrap() else {
        panic!("expected a PAPX change");
    };
    // [MS-DOC] 2.6.2. Every operand appears in physical and logical form.
    assert!(after.ends_with(&[
        0x03, 0x24, 1, 0x0f, 0x84, 104, 1, 0x0e, 0x84, 60, 0, 0x11, 0x84, 136, 255, 0x61, 0x24, 1,
        0x5e, 0x84, 104, 1, 0x5d, 0x84, 60, 0, 0x60, 0x84, 136, 255,
    ]));
    let doc = reopen(&commit.into_package());
    let p = doc.body_paragraph(Position::new(0)).unwrap().unwrap();
    assert!(P::matches_all(&settings, p.properties()));
}
