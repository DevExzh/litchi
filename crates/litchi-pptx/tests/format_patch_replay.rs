//! Slide formatting is either durable in both directions or explicitly local.
use litchi_core::{OwnedSource, Position, edit::RefusalKind};
use litchi_pptx::{
    Error, Package,
    opened::{
        self, CharacterFormat, DrawingFormat, ParagraphFormat, TextAssignment, TextFrameFormat,
        TextProperties, TextTarget,
    },
    source,
};
use std::sync::Arc;

const DECK: &[u8] = include_bytes!("../../../test-data/ooxml/pptx/shapes.pptx");

fn slide(bytes: &[u8]) -> Vec<u8> {
    Package::from_bytes(bytes)
        .unwrap()
        .opc()
        .unwrap()
        .get_part(&litchi_opc::PackURI::new("/ppt/slides/slide1.xml").unwrap())
        .unwrap()
        .blob()
        .to_vec()
}

fn assignment(family: usize) -> TextAssignment<'static> {
    let mut drawing = DrawingFormat::default();
    let mut character = CharacterFormat::default();
    let mut paragraph = ParagraphFormat::default();
    let mut frame = TextFrameFormat::default();
    match family {
        0 => drawing.rotation = Some(60_000),
        1 => drawing.flip_h = Some(true),
        2 => drawing.line_width = Some(12700),
        3 => drawing.cap = Some("rnd"),
        4 => character.language = Some(Some("fr-CA")),
        5 => character.baseline = Some(Some(14567)),
        6 => paragraph.space_before = Some(Some(1200)),
        7 => paragraph.indent = Some(Some(12700)),
        8 => frame.insets = Some(Some([12700; 4])),
        9 | 10 => {
            let properties = if family == 9 {
                TextProperties::default().with_paragraph_latin(Some("Liberation Sans"))
            } else {
                character.east_asian = Some(Some("Noto Sans CJK JP"));
                TextProperties::default().with_character_format(character)
            };
            return TextAssignment::new(
                TextTarget::Paragraph {
                    shape: Position::new(0),
                    paragraph: Position::new(0),
                },
                properties,
            );
        },
        _ => unreachable!(),
    }
    TextAssignment::new(
        TextTarget::Shape {
            shape: Position::new(0),
        },
        TextProperties::default()
            .with_drawing_format(drawing)
            .with_character_format(character)
            .with_paragraph_format(paragraph)
            .with_text_frame(frame),
    )
}

#[test]
fn formatting_serialization_never_publishes_an_unreadable_source_patch() {
    let input = source::Package::from_read_at(Arc::new(OwnedSource::new(DECK.to_vec()))).unwrap();
    for family in 0..11 {
        let mut edit = input.edit().unwrap();
        edit.set_text_properties(0usize, &[assignment(family)])
            .unwrap();
        let (output, patch) = edit.commit().unwrap().into_parts();
        let original = slide(DECK);
        let updated = slide(&output.to_bytes().unwrap());
        assert_ne!(original, updated);
        let inverse = patch.inverse();
        assert_eq!(patch.to_bytes().is_ok(), inverse.to_bytes().is_ok());
        for (before, step, expected) in [(&input, &patch, updated), (&output, &inverse, original)] {
            let replayed = before.apply(step).unwrap().into_package();
            assert_eq!(slide(&replayed.to_bytes().unwrap()), expected);
            match step.to_bytes() {
                Ok(bytes) => {
                    let decoded = source::Patch::from_bytes(&bytes).unwrap();
                    let replayed = before.apply(&decoded).unwrap().into_package();
                    assert_eq!(slide(&replayed.to_bytes().unwrap()), expected);
                },
                Err(Error::Refused(reason)) => {
                    assert_eq!(reason.kind(), RefusalKind::UnsupportedOperation);
                    assert_eq!(reason.operation(), "set_text_properties");
                },
                Err(e) => panic!("unexpected serialization error for {family}: {e}"),
            }
        }
    }
}

#[test]
fn eager_format_patches_round_trip_and_undo() {
    let input = Package::from_bytes(DECK).unwrap();
    for family in 0..11 {
        let mut edit = input.edit().unwrap();
        edit.set_text_properties(0usize, &[assignment(family)])
            .unwrap();
        let output = edit.commit().unwrap();
        let after = output.package().to_bytes().unwrap();
        let inverse = output.patch().inverse();
        for (before, step, expected) in [
            (DECK, output.patch(), after.as_slice()),
            (after.as_slice(), &inverse, DECK),
        ] {
            let decoded =
                opened::Patch::from_bytes(&step.to_bytes().unwrap(), opened::Limits::default())
                    .unwrap();
            let applied = Package::from_bytes(before)
                .unwrap()
                .apply(&decoded)
                .unwrap();
            assert_eq!(
                slide(&applied.package().to_bytes().unwrap()),
                slide(expected)
            );
        }
    }
}
