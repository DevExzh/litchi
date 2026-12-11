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
fn character_spacing_preserves_independent_size_and_toggle_assignments() {
    use crate::parts::chp::CharacterProperties;
    use crate::sprm_operations::SPRM_C_HPS;

    let mut group = vec![0x35, 0x08, 0x81, 0x43, 0x4a, 48, 0];
    group.extend_from_slice(&[0x40, 0x88, 50, 0]);
    let properties = CharacterProperties::from_sprm(&group).unwrap();
    assert_eq!(properties.is_bold, Some(true));
    assert_eq!(properties.char_spacing, Some(50));
    assert_eq!(properties.font_size, Some(48));
    assert!(!properties.requires_ordered_format_check);
    assert_eq!(select_sprms(&group, &[SPRM_C_HPS]).unwrap(), group[3..7]);

    group.extend_from_slice(&[0x33, 0x2a, 0]);
    let reset = CharacterProperties::from_sprm(&group).unwrap();
    assert!(reset.requires_ordered_format_check);
    assert!(select_sprms(&group, &[SPRM_C_HPS]).unwrap().is_empty());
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

#[test]
fn editor_decodes_surrogates_across_logically_adjacent_unicode_pieces() {
    let mut editor = editor();
    let mut first = editor.pieces[0].clone();
    first.start = 0;
    first.end = 2;
    first.unicode = true;
    let mut second = first.clone();
    second.start = 2;
    second.end = 4;
    second.fc = editor.word.len() as u32;
    for u in [0xde04u16, u16::from(b'B')] {
        editor.word.extend_from_slice(&u.to_le_bytes());
    }
    first.fc = editor.word.len() as u32;
    for u in [u16::from(b'A'), 0xd83d] {
        editor.word.extend_from_slice(&u.to_le_bytes());
    }
    editor.pieces = vec![first, second];
    assert_eq!(editor.decode_text_range(0, 4).unwrap(), "A😄B");
    assert_eq!(editor.decode_text_range(1, 3).unwrap(), "😄");
    assert!(editor.decode_text_range(0, 2).is_err());
    assert!(editor.decode_text_range(2, 4).is_err());
    editor.pieces[1].unicode = false;
    assert!(editor.decode_text_range(0, 4).is_err());
}

#[test]
fn a_cancelled_wall_cannot_back_an_ordinary_format_edit() {
    let mut editor = editor();
    let group = [
        0x0c, 0x2a, 7, 0x83, 0x2a, 1, 0x0c, 0x2a, 2, 0x83, 0x2a, 0, 0x89, 0xca, 7, 1, 0, 0, 0, 0,
        0, 0,
    ];
    editor
        .set_character_sprms(
            0,
            1,
            &[SPRM_C_ICO_HIGHLIGHT, SPRM_C_WALL, SPRM_C_PROP_RMARK_CURRENT],
            &group,
        )
        .unwrap();
    let file = crate::Package::from_bytes(&editor.finish().unwrap()).unwrap();
    let target = crate::body_text::TextTarget::body_paragraph(litchi_core::Position::new(0));
    let attempt = file.edit_with_formatting(
        Default::default(),
        &[crate::formatting::Assignment::Run(
            target,
            crate::formatting::RunValue::Highlight(crate::parts::chp::HighlightColor::Cyan),
        )],
    );
    assert!(attempt.is_err());
    let mut review = file.edit_tracked_revisions().unwrap();
    review.reject(0).unwrap();
    let (rejected, _) = review.commit().unwrap().into_parts();
    let para = rejected
        .document()
        .body_paragraph(litchi_core::Position::new(0))
        .unwrap()
        .unwrap();
    assert_eq!(
        para.iter_runs().next().unwrap().properties().highlight,
        Some(crate::parts::chp::HighlightColor::Blue)
    );
}

#[test]
fn clearing_a_saved_color_cannot_publish_a_false_automatic_color() {
    let mut editor = editor();
    let group = [
        0x42, 0x2a, 6, 0x83, 0x2a, 1, 0x42, 0x2a, 2, 0x89, 0xca, 7, 1, 0, 0, 0, 0, 0, 0,
    ];
    editor
        .set_character_sprms(
            0,
            1,
            &[
                crate::sprm_operations::SPRM_C_ICO,
                SPRM_C_WALL,
                SPRM_C_PROP_RMARK_CURRENT,
            ],
            &group,
        )
        .unwrap();
    let input = editor.finish().unwrap();
    let file = crate::Package::from_bytes(&input).unwrap();
    let mut edit = file.edit().unwrap();
    assert!(
        edit.set_character_value(
            crate::body_text::TextTarget::BodySpan {
                paragraph: litchi_core::Position::new(0),
                start: 0,
                end: 1
            },
            crate::body_text::CharacterValue::Color(None)
        )
        .is_err()
    );
    assert_eq!(
        edit.commit().unwrap().into_package().to_bytes().unwrap(),
        input
    );
}

#[test]
fn an_empty_character_target_keeps_its_typed_refusal() {
    let mut builder = crate::Builder::new();
    builder.add_paragraph("").unwrap();
    let p = builder.build().unwrap();
    let target = crate::body_text::TextTarget::body_paragraph(litchi_core::Position::new(0));
    for value in [
        crate::formatting::RunValue::Highlight(crate::parts::chp::HighlightColor::Yellow),
        crate::formatting::RunValue::Underline(crate::parts::chp::UnderlineStyle::Single),
    ] {
        assert!(matches!(
            p.edit_with_formatting(
                Default::default(),
                &[crate::formatting::Assignment::Run(target, value)]
            ),
            Err(crate::package::edit::Error::Body(
                crate::body_text::Error::Refused(crate::body_text::Refusal::EmptyParagraph)
            ))
        ));
    }
}
