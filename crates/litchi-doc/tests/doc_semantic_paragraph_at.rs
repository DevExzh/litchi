//! Regression coverage for ordinal semantic paragraph queries.

use litchi_core::Position;
use litchi_doc::builder::Builder;
use litchi_doc::raw::Reader;
use litchi_doc::writer::CharacterFormatting;
use std::io::Cursor;

#[test]
fn paragraph_at_matches_materialized_paragraphs_and_preserves_runs() {
    let mut writer = Builder::new();
    writer.add_paragraph("first").unwrap();
    writer
        .add_paragraph_runs(
            vec![
                (
                    "bold".to_string(),
                    CharacterFormatting {
                        bold: Some(true),
                        ..CharacterFormatting::default()
                    },
                ),
                (
                    " 😀".to_string(),
                    CharacterFormatting {
                        italic: Some(true),
                        ..CharacterFormatting::default()
                    },
                ),
            ],
            Default::default(),
        )
        .unwrap();
    writer.add_paragraph("third").unwrap();

    let mut output = Cursor::new(Vec::new());
    writer.build().unwrap().write_to(&mut output).unwrap();
    let mut package = Reader::from_reader(Cursor::new(output.into_inner())).unwrap();
    let document = package.document().unwrap();
    let materialized = document.paragraphs().unwrap();

    assert_eq!(materialized.len(), 3);
    for (position, expected) in materialized.iter().enumerate() {
        let actual = document
            .paragraph_at(Position::new(position))
            .unwrap()
            .expect("materialized paragraph must be selectable");
        assert_eq!(actual.text().unwrap(), expected.text().unwrap());

        let expected_runs = expected.runs().unwrap();
        let actual_runs = actual.runs().unwrap();
        assert_eq!(actual_runs.len(), expected_runs.len());
        for (actual_run, expected_run) in actual_runs.iter().zip(expected_runs.iter()) {
            assert_eq!(actual_run.text().unwrap(), expected_run.text().unwrap());
            assert_eq!(actual_run.properties(), expected_run.properties());
        }
    }
    assert!(
        document
            .paragraph_at(Position::new(materialized.len()))
            .unwrap()
            .is_none()
    );
}

#[test]
fn paragraphs_iter_decodes_forward_without_ordinal_restarts() {
    let mut writer = Builder::new();
    for text in ["first", "second", "third"] {
        writer.add_paragraph(text).unwrap();
    }
    let mut output = Cursor::new(Vec::new());
    writer.build().unwrap().write_to(&mut output).unwrap();
    let mut package = Reader::from_reader(Cursor::new(output.into_inner())).unwrap();
    let document = package.document().unwrap();
    let text = document
        .paragraphs_iter()
        .map(|paragraph| paragraph.unwrap().text().unwrap().to_owned())
        .collect::<Vec<_>>();
    assert_eq!(text, ["first", "second", "third"]);
}

/// Every body block paragraph that is an ordinary body paragraph maps to
/// the ordinal of the same text, in order, on repeated lookups.
#[test]
fn body_edit_positions_follow_the_ordinary_paragraphs() {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/microsoft-office/word/word-text-structure.doc");
    let mut package = Reader::from_reader(Cursor::new(std::fs::read(path).unwrap())).unwrap();
    let document = package.document().unwrap();
    let blocks = document.body_blocks().unwrap();
    let ordinary: Vec<&str> = document
        .body_paragraphs()
        .collect::<Result<_, _>>()
        .unwrap();
    let mut mapped = Vec::new();
    for round in 0..2 {
        let mut positions = Vec::new();
        let mut index = 0;
        while blocks.paragraph_text(Position::new(index)).is_some() {
            if let Some(at) = document.body_edit_position(Position::new(index)).unwrap() {
                assert_eq!(
                    Some(ordinary[at.get()]),
                    blocks.paragraph_text(Position::new(index))
                );
                positions.push(at.get());
            }
            index += 1;
        }
        assert!(positions.windows(2).all(|w| w[0] < w[1]));
        assert!(!positions.is_empty());
        if round == 1 {
            assert_eq!(positions, mapped);
        }
        mapped = positions;
    }
}
