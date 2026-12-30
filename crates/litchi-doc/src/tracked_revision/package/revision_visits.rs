use super::RevisionEditor;
use crate::{Builder, CharacterFormatting, TextRevision};
use std::cell::Cell;

thread_local! {
    pub(super) static VISITS: Cell<usize> = const { Cell::new(0) };
}

#[test]
fn ordered_revisions_visit_only_their_own_pieces() {
    let mut builder = Builder::new();
    for _ in 0..128 {
        builder
            .add_paragraph_runs(
                vec![
                    (
                        "X".into(),
                        CharacterFormatting {
                            deletion_revision: Some(TextRevision::new("Bob")),
                            ..Default::default()
                        },
                    ),
                    (
                        "Y".into(),
                        CharacterFormatting {
                            insertion_revision: Some(TextRevision::new("Ada")),
                            ..Default::default()
                        },
                    ),
                ],
                Default::default(),
            )
            .unwrap();
    }
    let bytes = builder.build().unwrap().to_bytes().unwrap();
    let editor = RevisionEditor::open(bytes, Default::default()).unwrap();
    VISITS.with(|n| n.set(0));
    let changes = editor.revisions().unwrap();
    assert_eq!(changes.len(), 256);
    let visits = VISITS.with(Cell::get);
    assert!(visits <= 2 * changes.len(), "{visits} piece visits");
}

#[test]
fn reused_and_out_of_order_pieces_survive_both_formatting_passes() {
    let raw = [80, 20, 24, 60].map(|fc| super::RawPiece {
        fc,
        start: 0,
        end: 4,
        unicode: true,
        prefix: [0; 2],
        prm: [0; 2],
    });
    let mut pieces = super::pieces::Pieces::new(&raw);
    for _ in 0..2 {
        for (start, end, expected) in [
            (24, 28, vec![20, 24]),
            (28, 32, vec![24]),
            (60, 84, vec![60, 80]),
        ] {
            let actual: Vec<_> = pieces.covering(start, end).unwrap().map(|p| p.fc).collect();
            assert_eq!(actual, expected);
        }
    }
}
