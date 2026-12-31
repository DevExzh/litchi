//! Saved and reopened undo patches for large dependent ranges.
use litchi_xls::Package;
use litchi_xls::cell_values::{Reference, SemanticPatch, Value};
use litchi_xls::writer::book::{self, Book, Cell, Formula, RichText, Sheet};

#[test]
fn result_text_is_not_charged_as_cell_edit_json() {
    let mut sheet = Sheet::new("Data");
    sheet.cells.push(Cell {
        row: 0,
        column: 0,
        xf: 0,
        value: book::Value::Number(7.),
        formula: None,
    });
    for row in 0..540 {
        sheet.cells.push(Cell {
            row,
            column: 1,
            xf: 0,
            value: book::Value::Text(RichText::plain(format!("{}7", "x".repeat(4000)))),
            formula: Some(Box::new(Formula::parse(r#"REPT("x",4000)&$A$1"#).unwrap())),
        });
    }
    let source = book::write(&Book {
        sheets: vec![sheet],
        ..Book::default()
    })
    .unwrap()
    .package;
    let original = source.to_bytes().unwrap();
    let mut edit = source.edit().unwrap();
    edit.set_value(0, Reference::new(0, 0).unwrap(), Value::Number(9.))
        .unwrap();
    let (target, patch) = edit.commit().unwrap().into_parts();
    let changed = target.to_bytes().unwrap();
    let redo = patch.semantic().to_deterministic_json().unwrap();
    let undo = patch.semantic().inverse().to_deterministic_json().unwrap();
    assert!(undo.len() < 3 * 1024 * 1024);
    let restored = apply(&changed, &undo);
    assert!(restored == original);
    assert!(apply(&restored, &redo) == changed);
}

fn apply(bytes: &[u8], json: &[u8]) -> Vec<u8> {
    let patch = SemanticPatch::from_deterministic_json(json).unwrap();
    Package::from_bytes(bytes)
        .unwrap()
        .apply_semantic(&patch)
        .unwrap()
        .package()
        .to_bytes()
        .unwrap()
}
