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
fn formatting_one_story_preserves_every_other_story() {
    use crate::body_text::{Story, TextTarget};
    use crate::formatting::{Assignment, RunValue};
    use crate::parts::chp::HighlightColor;

    // One two-CP paragraph per FIB slot, including the retired macro story.
    let mut builder = crate::Builder::new();
    for text in ["a", "b", "c", "d", "e", "f", "g", "h"] {
        builder.add_paragraph(text).unwrap();
    }
    let mut source = RevisionEditor::open(
        builder.build().unwrap().to_bytes().unwrap(),
        Limits::default(),
    )
    .unwrap();
    assert_eq!(
        source.main_story_text().unwrap(),
        "a\rb\rc\rd\re\rf\rg\rh\r"
    );
    source.main_ccp = 2;
    for slot in 0..8 {
        put_u32(&mut source.word, FIB_CCP_TEXT + slot * 4, 2).unwrap();
    }
    source.commit_in_place().unwrap();
    let bytes = source.finish().unwrap();
    let file = crate::Package::from_bytes(&bytes).unwrap();
    let before = RevisionEditor::open(bytes, Limits::default()).unwrap();
    for (story, start) in Story::ALL.into_iter().zip([0, 2, 4, 8, 10, 12, 14]) {
        let target = TextTarget::StoryParagraph {
            story,
            position: litchi_core::Position::new(0),
        };
        let edit = file
            .edit_with_formatting(
                Default::default(),
                &[Assignment::Run(
                    target,
                    RunValue::Highlight(HighlightColor::Cyan),
                )],
            )
            .unwrap();
        let output = edit.commit().unwrap().into_package().to_bytes().unwrap();
        let after = RevisionEditor::open(output, Limits::default()).unwrap();
        assert_eq!(
            before.decode_text_range(0, 16).unwrap(),
            after.decode_text_range(0, 16).unwrap()
        );
        for cp in 0..16 {
            let mut expected = before.character_grpprl_at(cp).unwrap();
            if cp == start {
                expected.extend_from_slice(&[0x0c, 0x2a, 3]);
            }
            assert_eq!(
                after.character_grpprl_at(cp).unwrap(),
                expected,
                "{story:?} at CP {cp}"
            );
        }
    }
}

#[test]
fn absent_header_textbox_never_selects_the_body_textbox() {
    use crate::body_text::{Error, Refusal, Story, TextTarget};
    use crate::formatting::{Assignment, RunValue};
    use crate::parts::chp::HighlightColor;

    let bytes =
        include_bytes!("../../../../../test-data/microsoft-office/word/word-visual-objects.doc");
    let file = crate::Package::from_bytes(bytes).unwrap();
    let format = |story| {
        Assignment::Run(
            TextTarget::StoryParagraph {
                story,
                position: litchi_core::Position::new(0),
            },
            RunValue::Highlight(HighlightColor::Cyan),
        )
    };
    assert!(matches!(
        file.edit_with_formatting(Default::default(), &[format(Story::HeaderTextbox)]),
        Err(crate::package::edit::Error::Body(Error::Refused(
            Refusal::TargetNotFound
        )))
    ));
    let edited = file
        .edit_with_formatting(Default::default(), &[format(Story::Textbox)])
        .unwrap()
        .commit()
        .unwrap()
        .into_package();
    let paragraphs = edited.document().story_paragraphs(Story::Textbox).unwrap();
    let run = paragraphs[0].iter_runs().next().unwrap();
    assert_eq!(run.text().unwrap(), "SHAPE_TEXTBOX_007");
    assert_eq!(run.properties().highlight, Some(HighlightColor::Cyan));
    assert_eq!(file.to_bytes().unwrap(), bytes);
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
    let (properties, source, _, _) =
        CharacterProperties::decode_chpx(&group, &mut Default::default()).unwrap();
    assert_eq!(properties.is_bold, Some(true));
    assert_eq!(properties.char_spacing, Some(50));
    assert_eq!(properties.font_size, Some(48));
    assert!(source.ordered.is_empty());
    assert_eq!(select_sprms(&group, &[SPRM_C_HPS]).unwrap(), group[3..7]);

    group.extend_from_slice(&[0x33, 0x2a, 0]);
    let (_, reset, _, _) =
        CharacterProperties::decode_chpx(&group, &mut Default::default()).unwrap();
    assert!(
        reset.checks().contains(
            crate::parts::chp::FormatChecks::BOLD | crate::parts::chp::FormatChecks::SIZE
        )
    );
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
