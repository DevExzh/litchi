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
fn direct_formatting_uses_source_limits_and_reversible_package_patches() {
    use litchi_doc::EditOptions;
    use litchi_doc::body_text::TransactionLimits;
    use litchi_doc::formatting::{Assignment, RunValue};
    use litchi_doc::parts::chp::HighlightColor;
    let source = mixed_runs();
    let original = source.to_bytes().unwrap();
    let position = Position::new(1);
    let run = TextTarget::BodySpan {
        paragraph: position,
        start: 6,
        end: 10,
    };
    let changes = [
        Assignment::Run(run, RunValue::Highlight(HighlightColor::Yellow)),
        Assignment::Run(run, RunValue::ComplexScriptLanguage(0x040d)),
        Assignment::OutlineLevel(position, 3),
    ];
    let limited = EditOptions::default().transaction_limits(TransactionLimits::new(2, 128, 256));
    assert!(source.edit_with_formatting(limited, &changes).is_err());
    let mut edit = source
        .edit_with_formatting(EditOptions::default(), &changes)
        .unwrap();
    edit.set_character_value(run, CharacterValue::Size(26))
        .unwrap();
    let (after, patch) = edit.commit().unwrap().into_parts();
    assert!(patch.has_auxiliary_changes());
    let reopened = Package::from_bytes(&after.to_bytes().unwrap()).unwrap();
    let p = reopened
        .document()
        .body_paragraph(position)
        .unwrap()
        .unwrap();
    assert_eq!(p.properties().outline_level, Some(3));
    let runs = p.runs().unwrap();
    assert_eq!(runs[1].properties().highlight, Some(HighlightColor::Yellow));
    assert_eq!(runs[1].properties().language_id_bidi, Some(0x040d));
    assert_eq!(runs[1].font_size(), Some(26));
    assert_ne!(runs[0].properties().highlight, Some(HighlightColor::Yellow));
    assert_eq!(
        after
            .apply(&patch.inverse())
            .unwrap()
            .into_package()
            .to_bytes()
            .unwrap(),
        original
    );
    let repeated = after
        .edit_with_formatting(EditOptions::default(), &changes)
        .unwrap()
        .commit()
        .unwrap();
    assert!(repeated.patch().is_noop());
    assert_eq!(source.to_bytes().unwrap(), original);
}

#[test]
fn inherited_heading_levels_refuse_conflicting_direct_outline_assignments() {
    use litchi_doc::formatting::Assignment;
    let source =
        Package::from_bytes(include_bytes!("../../../test-data/ole/doc/Lists.doc")).unwrap();
    let pos = Position::new(0);
    let mut edit = source.edit().unwrap();
    edit.set_paragraph_style(pos, 1).unwrap();
    let styled = edit.commit().unwrap().into_package();
    let same = styled
        .edit_with_formatting(Default::default(), &[Assignment::OutlineLevel(pos, 0)])
        .unwrap()
        .commit()
        .unwrap();
    assert!(same.patch().is_noop());
    assert!(
        styled
            .edit_with_formatting(Default::default(), &[Assignment::OutlineLevel(pos, 3)])
            .is_err()
    );
    let different = styled
        .edit_with_formatting(
            Default::default(),
            &[
                Assignment::ParagraphStyle(pos, 0),
                Assignment::OutlineLevel(pos, 3),
            ],
        )
        .unwrap()
        .commit()
        .unwrap()
        .into_package();
    assert_eq!(
        different
            .document()
            .body_paragraph(pos)
            .unwrap()
            .unwrap()
            .properties()
            .outline_level,
        Some(3)
    );
}

#[test]
fn row_border_edits_preserve_original_indirect_data_and_inline_fallbacks() {
    use litchi_doc::formatting::Assignment;
    use litchi_doc::parts::tap::{BorderStyle, BorderType};
    use litchi_doc::writer::tap::TableBorders;

    let original = include_bytes!("../../../test-data/ole/doc/commented-table.doc");
    let source = Package::from_bytes(original).unwrap();
    let before = source.shared_source().open_stream(&["Data"]).unwrap();
    let index = Position::new(0);
    let top = BorderStyle {
        border_type: BorderType::Double,
        width: 12,
        color: Some((55, 74, 125)),
        spacing: 0,
        shadow: false,
        frame: false,
    };
    let border = Assignment::TableBorders(
        index,
        TableBorders {
            top: Some(top),
            ..Default::default()
        },
    );
    let (after, patch) = source
        .edit_with_formatting(Default::default(), &[border])
        .unwrap()
        .commit()
        .unwrap()
        .into_parts();
    let new_data = after.shared_source().open_stream(&["Data"]).unwrap();
    assert!(new_data.len() > before.len());
    assert!(new_data.starts_with(&before));
    let reopened = Package::from_bytes(&after.to_bytes().unwrap()).unwrap();
    let old = source.document().body_table(index).unwrap().unwrap();
    let table = reopened.document().body_table(index).unwrap().unwrap();
    for (prev, row) in old.rows().unwrap().iter().zip(table.rows().unwrap()) {
        let p = prev.properties().unwrap();
        let q = row.properties().unwrap();
        assert_eq!(q.border_top, Some(top));
        assert_eq!(
            (q.border_left, q.border_bottom, q.border_vertical),
            (p.border_left, p.border_bottom, p.border_vertical)
        );
        assert_eq!(q.cell_boundaries, p.cell_boundaries);
        assert_eq!(q.cell_properties.len(), p.cell_properties.len());
        for (a, b) in q.cell_properties.iter().zip(&p.cell_properties) {
            assert_eq!(a.borders, b.borders);
        }
    }
    assert!(
        reopened
            .edit_with_formatting(Default::default(), &[border])
            .unwrap()
            .commit()
            .unwrap()
            .patch()
            .is_noop()
    );
    assert_eq!(
        after
            .apply(&patch.inverse())
            .unwrap()
            .into_package()
            .to_bytes()
            .unwrap(),
        original
    );
}

#[test]
fn both_sides_of_a_joined_section_paragraph_receive_the_outline_level() {
    use litchi_cfb::{OleFile, OleFileLimits, OleWriter};
    use litchi_doc::formatting::Assignment;
    use litchi_doc::parts::piece_table::PieceTable;

    let mut b = Builder::new();
    b.add_paragraph("First").unwrap();
    b.add_paragraph_runs(
        vec![("Second".into(), Default::default())],
        ParagraphFormatting {
            space_before: Some(120),
            ..Default::default()
        },
    )
    .unwrap();
    b.add_paragraph("Last").unwrap();
    b.add_section_break_at_cp(6).unwrap();
    let doc = b.build().unwrap();
    let reader = doc.document();
    let tab = if reader.fib().which_table_stream() {
        "1Table"
    } else {
        "0Table"
    };
    let mut ole = OleFile::open(
        Cursor::new(doc.to_bytes().unwrap()),
        OleFileLimits::default(),
    )
    .unwrap();
    let t = ole.open_stream(&[tab]).unwrap();
    let (fc, len) = reader.fib().get_table_pointer(33).unwrap();
    let pieces = PieceTable::parse(&t[fc as usize..(fc + len) as usize]).unwrap();
    let at = pieces.cp_to_fc(5).unwrap() as usize;
    let mut writer = OleWriter::new();
    for path in ole.list_streams() {
        let names = path.iter().map(String::as_str).collect::<Vec<_>>();
        let mut data = ole.open_stream(&names).unwrap();
        if names == ["WordDocument"] {
            assert_eq!(data[at], b'\r');
            data[at] = 12;
        }
        writer.create_stream(&names, &data).unwrap();
    }
    let mut bytes = Cursor::new(Vec::new());
    writer.write_to(&mut bytes).unwrap();
    let joined = Package::from_bytes(&bytes.into_inner()).unwrap();
    let first = Position::new(0);
    assert_eq!(
        joined
            .document()
            .body_paragraph(first)
            .unwrap()
            .unwrap()
            .text()
            .unwrap(),
        "First\x0cSecond"
    );
    let edited = joined
        .edit_with_formatting(Default::default(), &[Assignment::OutlineLevel(first, 4)])
        .unwrap()
        .commit()
        .unwrap()
        .into_package();
    let read = Package::from_bytes(&edited.to_bytes().unwrap())
        .unwrap()
        .document();
    assert_eq!(
        read.body_paragraph(first)
            .unwrap()
            .unwrap()
            .properties()
            .outline_level,
        Some(4)
    );
    assert_ne!(
        read.body_paragraph(Position::new(1))
            .unwrap()
            .unwrap()
            .properties()
            .outline_level,
        Some(4)
    );
}

#[test]
fn paragraph_style_applies_to_the_mark_but_character_overrides_stop_before_it() {
    use litchi_doc::body_text::CharacterProperty;
    use litchi_doc::formatting::Assignment;
    let source =
        Package::from_bytes(include_bytes!("../../../test-data/ole/doc/Lists.doc")).unwrap();
    let first = Position::new(0);
    let assignments = [
        Assignment::ParagraphStyle(first, 1),
        Assignment::Toggle(
            TextTarget::body_paragraph(first),
            CharacterProperty::Bold,
            false,
        ),
    ];
    let out = source
        .edit_with_formatting(Default::default(), &assignments)
        .unwrap()
        .commit()
        .unwrap()
        .into_package();
    let document = out.document();
    let paragraph = document.body_paragraph(first).unwrap().unwrap();
    assert_eq!(paragraph.properties().style_index, Some(1));
    assert!(
        paragraph
            .iter_runs()
            .all(|run| run.properties().is_bold == Some(false))
    );
    let repeated = out
        .edit_with_formatting(Default::default(), &assignments)
        .unwrap()
        .commit()
        .unwrap();
    assert!(repeated.patch().is_noop());
}
