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
    for (first, second) in [(0, 9), (9, 0)] {
        let mut edit = package.edit().unwrap();
        edit.swap_paragraphs(Position::new(first), Position::new(second))
            .unwrap_err();
        assert_eq!(edit.changes().unwrap().len(), 0, "{first} {second}");
        assert!(!edit.commit().unwrap().diagnostics().changed());
    }
    for (first, second) in [(0, 1), (1, 0), (0, 2), (2, 0)] {
        let swapped = swap(&package, first, second);
        let found = texts(&swapped);
        let index = first.max(second);
        assert_eq!(found[0], if index == 1 { "Two" } else { "Three" });
        assert!(found[index].starts_with("One"));
        let notes = swapped.document().footnotes().unwrap();
        assert_eq!(notes.len(), 1);
        assert!(notes[0].text().contains("Note"));
        assert_eq!(notes[0].reference_position, if index == 1 { 7 } else { 13 });
        let back = texts(&swap(&swapped, first, second));
        assert_eq!(back, texts(&package));
    }
}

/// `A`, `B`, a table, `C`, `D`, and the texts of the paragraphs before and
/// behind the table.
fn sides(edit: impl FnOnce(&mut litchi_doc::Edit<'_>)) -> [Vec<String>; 2] {
    let mut builder = Builder::new();
    builder.add_paragraph("A").unwrap();
    builder.add_paragraph("B").unwrap();
    builder.add_table_in_flow(1, 1).unwrap();
    builder.add_paragraph("C").unwrap();
    builder.add_paragraph("D").unwrap();
    // The builder puts an empty paragraph behind the table.
    let mut blank = builder.build().unwrap().edit().unwrap();
    blank.remove_paragraph(Position::new(2)).unwrap();
    let package = blank.commit().unwrap().into_package();
    let mut change = package.edit().unwrap();
    edit(&mut change);
    let package = change.commit().unwrap().into_package();
    let document = package.document();
    let text = document.text().unwrap();
    let table = text.find('\u{7}').expect("the table");
    let mut sides = [Vec::new(), Vec::new()];
    for (at, letter) in text.char_indices().filter(|(_, c)| c.is_alphabetic()) {
        sides[usize::from(at > table)].push(letter.to_string());
    }
    sides
}

#[test]
fn a_table_between_two_paragraphs_keeps_its_place() {
    let position = Position::new;
    assert_eq!(
        sides(|edit| edit.swap_paragraphs(position(1), position(2)).unwrap()),
        [["A", "C"], ["B", "D"]]
    );
    let beside = |from, anchor, behind| {
        sides(move |edit| {
            edit.move_paragraph_beside(position(from), position(anchor), behind)
                .unwrap();
        })
    };
    let all = |before: &[&str], behind: &[&str]| {
        [before, behind].map(|side| side.iter().map(ToString::to_string).collect::<Vec<_>>())
    };
    assert_eq!(beside(0, 1, true), all(&["B", "A"], &["C", "D"]));
    assert_eq!(beside(3, 1, true), all(&["A", "B", "D"], &["C"]));
    assert_eq!(beside(2, 1, true), all(&["A", "B", "C"], &["D"]));
    assert_eq!(beside(1, 2, false), all(&["A"], &["B", "C", "D"]));
    assert_eq!(beside(0, 0, true), all(&["A", "B"], &["C", "D"]));
}
