//! Exchanging two body paragraphs in one native edit.

use litchi_core::Position;
use litchi_doc::body_text::StoryParagraph;
use litchi_doc::{Builder, Package};

fn build(paragraphs: &[&str]) -> Package {
    let mut builder = Builder::new();
    for text in paragraphs {
        builder.add_paragraph(text).unwrap();
    }
    builder.build().unwrap()
}

fn texts(package: &Package) -> Vec<String> {
    let paragraphs = package.document().paragraphs().unwrap();
    let text = |p: &litchi_doc::Paragraph| p.text().unwrap().trim_end().to_owned();
    paragraphs.iter().map(text).collect()
}

fn swap(package: &Package, first: usize, second: usize) -> Package {
    let mut edit = package.edit().unwrap();
    edit.swap_paragraphs(Position::new(first), Position::new(second))
        .unwrap();
    edit.commit().unwrap().into_package()
}

#[test]
fn positions_come_in_either_order() {
    let package = build(&["One", "Two", "Three"]);
    for (first, second, expected) in [
        (0, 1, ["Two", "One", "Three"]),
        (1, 0, ["Two", "One", "Three"]),
        (0, 2, ["Three", "Two", "One"]),
        (2, 1, ["One", "Three", "Two"]),
    ] {
        assert_eq!(texts(&swap(&package, first, second)), expected);
    }
}

#[test]
fn equal_positions_change_nothing() {
    let package = build(&["One", "Two"]);
    let mut edit = package.edit().unwrap();
    edit.swap_paragraphs(Position::new(1), Position::new(1))
        .unwrap();
    assert_eq!(edit.changes().unwrap().len(), 0);
    assert!(!edit.commit().unwrap().diagnostics().changed());
    let mut edit = package.edit().unwrap();
    edit.swap_paragraphs(Position::new(2), Position::new(2))
        .unwrap_err();
}

#[test]
fn a_refused_swap_stages_nothing() {
    let mut edit = build(&["One", "Two", "Three"]).edit().unwrap();
    let mut note = StoryParagraph::default();
    note.text = "Note";
    edit.insert_note(3, false, &note).unwrap();
    let package = edit.commit().unwrap().into_package();
    for (first, second) in [(0, 2), (2, 0), (0, 9)] {
        let mut edit = package.edit().unwrap();
        edit.swap_paragraphs(Position::new(first), Position::new(second))
            .unwrap_err();
        assert_eq!(edit.changes().unwrap().len(), 0, "{first} {second}");
        assert!(!edit.commit().unwrap().diagnostics().changed());
    }
    // Neighbours exchange their places when only one of them can move.
    for (first, second) in [(0, 1), (1, 0)] {
        let swapped = swap(&package, first, second);
        let found = texts(&swapped);
        assert_eq!(found[0], "Two");
        assert!(found[1].starts_with("One"));
        let back = texts(&swap(&swapped, first, second));
        assert_eq!(back, texts(&package));
    }
}
