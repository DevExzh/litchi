//! Structural placements refer to blocks in the original document.
#![cfg(feature = "doc")]

use litchi_ops::{BatchMode, File, Placement, batch, open_bytes};

const LAYOUT: &[u8] =
    include_bytes!("../../../test-data/microsoft-office/word/word-tables-layout.doc");

fn document(file: &File) -> litchi_doc::Document {
    litchi_doc::Package::from_bytes(&file.to_bytes().unwrap())
        .unwrap()
        .document()
}

fn check_batch(file: &File, json: &str, expected: &File) {
    let ops = batch::from_bytes(json.as_bytes(), &batch::SourceLimits::default()).unwrap();
    let original = file.to_bytes().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let changed = file.batch(&ops, mode).unwrap();
        let bytes = changed.file().to_bytes().unwrap();
        assert!(bytes != original, "{mode:?} {json}");
        assert!(bytes == expected.to_bytes().unwrap(), "{mode:?} {json}");
        let undone = changed.patch().inverse().apply(changed.file()).unwrap();
        assert!(undone.to_bytes().unwrap() == original);
    }
}

#[test]
fn moving_the_same_ordinal_across_a_table_preserves_the_endnote() {
    let file = open_bytes(LAYOUT.to_vec()).unwrap();
    let before = file
        .move_to("/body/p[11]", Placement::after("/body/p[3]").unwrap())
        .unwrap();
    let after = before
        .move_to("/body/p[4]", Placement::before("/body/p[5]").unwrap())
        .unwrap();
    let back = after
        .move_to("/body/p[4]", Placement::after("/body/p[3]").unwrap())
        .unwrap();
    for (file, behind) in [(&after, true), (&before, false), (&back, false)] {
        let doc = document(file);
        let table = doc.tables().unwrap()[0].cp_range().unwrap();
        let notes = doc.endnotes().unwrap();
        assert_eq!(notes.len(), 1);
        assert_eq!(notes[0].reference_position >= table.end(), behind);
        assert_eq!(notes[0].reference_position < table.start(), !behind);
    }
    check_batch(
        &before,
        r#"[{"command":"move","path":"/body/p[4]","before":"/body/p[5]"}]"#,
        &after,
    );
    check_batch(
        &after,
        r#"[{"command":"move","path":"/body/p[4]","after":"/body/p[3]"}]"#,
        &back,
    );
}
