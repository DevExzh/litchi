use super::*;
use crate::sprm_operations::{SPRM_C_ICO_HIGHLIGHT, SPRM_C_PROP_RMARK_CURRENT};

fn editor() -> RevisionEditor {
    let mut builder = crate::Builder::new();
    builder.add_paragraph("ordinary").unwrap();
    RevisionEditor::open(
        builder.build().unwrap().to_bytes().unwrap(),
        Limits::default(),
    )
    .unwrap()
}

#[test]
fn run_edits_preserve_history_and_rejection_restores_it() {
    let mut editor = editor();
    let history = [0x0c, 0x2a, 7, 0x35, 0x08, 1];
    let mut grp = history.to_vec();
    grp.extend_from_slice(&[0x83, 0x2a, 1, 0x0c, 0x2a, 2, 0x35, 0x08, 0]);
    grp.extend_from_slice(&[0x89, 0xca, 7, 1, 0, 0, 0, 0, 0, 0]);
    editor
        .set_character_sprms(
            0,
            1,
            &[
                SPRM_C_ICO_HIGHLIGHT,
                SPRM_C_F_BOLD,
                SPRM_C_WALL,
                SPRM_C_PROP_RMARK_CURRENT,
            ],
            &grp,
        )
        .unwrap();
    let before = editor.character_groups(0, 1).unwrap()[0].to_vec();
    let wall = before
        .windows(3)
        .position(|v| v == [0x83, 0x2a, 1])
        .unwrap();
    editor
        .set_character_sprms(0, 1, &[SPRM_C_ICO_HIGHLIGHT], &[0x0c, 0x2a, 3])
        .unwrap();
    editor
        .set_character_bold_override(0, 1, Some(true))
        .unwrap();
    assert!(editor.character_groups(0, 1).unwrap()[0].starts_with(&before[..wall + 3]));
    editor.reject(0).unwrap();
    assert_eq!(editor.character_groups(0, 1).unwrap()[0], &before[..wall]);
}

#[test]
fn a_reset_after_an_override_starts_a_new_edit_domain() {
    let mut editor = editor();
    let group = [0x0c, 0x2a, 7, 0x35, 0x08, 1, 0x33, 0x2a, 0];
    editor
        .set_character_sprms(
            0,
            1,
            &[
                SPRM_C_ICO_HIGHLIGHT,
                SPRM_C_F_BOLD,
                crate::sprm_operations::SPRM_C_PLAIN,
            ],
            &group,
        )
        .unwrap();
    assert_eq!(
        editor
            .uniform_character_sprms(0, 1, &[SPRM_C_ICO_HIGHLIGHT])
            .unwrap(),
        Some(Vec::new())
    );
    assert_eq!(editor.uniform_bold_override(0, 1).unwrap(), Some(None));
    let before = editor.character_groups(0, 1).unwrap()[0].to_vec();
    editor
        .set_character_sprms(0, 1, &[SPRM_C_ICO_HIGHLIGHT], &[0x0c, 0x2a, 7])
        .unwrap();
    assert!(editor.character_groups(0, 1).unwrap()[0].starts_with(&before));
    assert!(editor.character_groups(0, 1).unwrap()[0].ends_with(&[0x33, 0x2a, 0, 0x0c, 0x2a, 7]));
}
