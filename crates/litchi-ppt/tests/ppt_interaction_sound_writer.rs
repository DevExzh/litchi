use litchi_cfb::{OleFile, OleFileLimits};
use litchi_ppt::animation::{AnimationInfo, AnimationSound, BuiltinSound};
use litchi_ppt::writer::Builder;
use litchi_ppt::{
    BuiltinId, Interaction, InteractionAction, InteractionLinkTarget, InteractionTrigger,
    TextInteraction, TextRange, raw::Reader,
};
use std::{io::Cursor, num::NonZeroU32};

fn write(writer: &mut Builder) -> Result<Vec<u8>, litchi_ppt::writer::WriteError> {
    let mut output = Cursor::new(Vec::new());
    litchi_ppt::raw::encode(writer, &mut output)?;
    Ok(output.into_inner())
}

/// Types of the records directly inside the document container.
fn document_child_types(package: Vec<u8>) -> Vec<u16> {
    let mut ole = OleFile::open(Cursor::new(package), OleFileLimits::default()).unwrap();
    let stream = ole.open_stream(&["PowerPoint Document"]).unwrap();
    let length = |at: usize| {
        usize::try_from(u32::from_le_bytes(
            stream[at + 4..at + 8].try_into().unwrap(),
        ))
        .unwrap()
    };
    assert_eq!(stream[2..4], 1000_u16.to_le_bytes());
    let end = 8 + length(0);
    let mut types = Vec::new();
    let mut at = 8;
    while at < end {
        types.push(u16::from_le_bytes([stream[at + 2], stream[at + 3]]));
        at += 8 + length(at);
    }
    types
}

fn minimal_wave() -> Vec<u8> {
    b"RIFF\x04\0\0\0WAVE".to_vec()
}

#[test]
fn action_only_builtin_sounds_are_collected_remapped_and_repeatable() {
    let mut writer = Builder::new();
    let slide = writer.add_slide().unwrap();
    writer.add_textbox(slide, 10, 10, 240, 40, "A😀BC").unwrap();

    let click = Interaction::new(
        InteractionTrigger::Click,
        InteractionAction::NoAction,
        InteractionLinkTarget::Nil,
    )
    .with_builtin_sound(BuiltinSound::Click);
    writer.set_last_shape_interaction(slide, click).unwrap();
    let hover = TextInteraction::new(
        TextRange::new(1, 3).unwrap(),
        Interaction::new(
            InteractionTrigger::MouseOver,
            InteractionAction::NoAction,
            InteractionLinkTarget::Nil,
        )
        .with_builtin_sound(BuiltinSound::Whoosh),
    )
    .unwrap();
    writer
        .set_last_shape_text_interaction(slide, hover)
        .unwrap();

    let first = write(&mut writer).unwrap();
    let second = write(&mut writer).unwrap();
    assert_eq!(first, second, "serialization must not remap writer state");

    let mut package = Reader::from_reader(Cursor::new(first)).unwrap();
    let presentation = package.presentation().unwrap();
    presentation
        .validate_interaction_sound_references()
        .unwrap();
    let sounds = presentation.embedded_sounds().unwrap().unwrap();
    assert_eq!(sounds.sound_id_seed, 2);
    assert_eq!(sounds.sounds.len(), 2);

    let read_slide = &presentation.slides().unwrap()[0];
    let shape = &read_slide.shape_interactions().unwrap()[0].interactions[0];
    let shape_sound = shape.sound(&sounds).unwrap();
    assert_eq!(shape_sound.name, "Click");
    assert_eq!(shape_sound.builtin_id, Some(BuiltinId::Click));
    shape.validate_sound_collection(&sounds).unwrap();

    let text = &read_slide.shape_text_interactions().unwrap()[0].interactions[0].interaction;
    let text_sound = text.sound(&sounds).unwrap();
    assert_eq!(text_sound.name, "Whoosh");
    assert_eq!(text_sound.builtin_id, Some(BuiltinId::Whoosh));
    text.validate_sound_collection(&sounds).unwrap();
}

#[test]
fn embedded_animation_sound_can_be_shared_by_shape_action() {
    let mut writer = Builder::new();
    let sound_id = writer
        .add_embedded_sound("Custom tone", minimal_wave())
        .unwrap();
    assert_eq!(writer.embedded_sound_count(), 1);
    let slide = writer.add_slide().unwrap();
    writer
        .add_textbox(slide, 10, 10, 240, 40, "Shared custom sound")
        .unwrap();

    let mut animation = AnimationInfo::new();
    animation.sound = Some(AnimationSound::embedded(
        "Custom tone",
        minimal_wave(),
        sound_id.get(),
    ));
    writer.set_shape_animation(slide, 0, animation).unwrap();

    let interaction = Interaction::new(
        InteractionTrigger::Click,
        InteractionAction::NoAction,
        InteractionLinkTarget::Nil,
    )
    .with_sound_reference(sound_id);
    writer
        .set_last_shape_interaction(slide, interaction)
        .unwrap();

    let mut package = Reader::from_reader(Cursor::new(write(&mut writer).unwrap())).unwrap();
    let presentation = package.presentation().unwrap();
    presentation
        .validate_interaction_sound_references()
        .unwrap();
    let sounds = presentation.embedded_sounds().unwrap().unwrap();
    assert_eq!(sounds.sounds.len(), 1);
    assert_eq!(sounds.sounds[0].name, "Custom tone");
    assert_eq!(sounds.sounds[0].data, minimal_wave());

    let read_slide = &presentation.slides().unwrap()[0];
    let read_interaction = &read_slide.shape_interactions().unwrap()[0].interactions[0];
    assert_eq!(read_interaction.sound(&sounds).unwrap().name, "Custom tone");
    let read_animation = &read_slide.animations().unwrap()[0].animation;
    let atom = read_animation.legacy_atom.as_ref().unwrap();
    assert!(atom.has_sound);
    assert_eq!(atom.sound_id_ref, sounds.sounds[0].id);
}

#[test]
fn action_only_embedded_sound_uses_the_explicit_registry() {
    let mut writer = Builder::new();
    let sound_id = writer
        .add_embedded_sound("Action tone", minimal_wave())
        .unwrap();
    let slide = writer.add_slide().unwrap();
    writer
        .add_textbox(slide, 10, 10, 240, 40, "Custom action sound")
        .unwrap();
    writer
        .set_last_shape_interaction(
            slide,
            Interaction::new(
                InteractionTrigger::Click,
                InteractionAction::NoAction,
                InteractionLinkTarget::Nil,
            )
            .with_sound_reference(sound_id),
        )
        .unwrap();

    let mut package = Reader::from_reader(Cursor::new(write(&mut writer).unwrap())).unwrap();
    let presentation = package.presentation().unwrap();
    presentation
        .validate_interaction_sound_references()
        .unwrap();
    let sounds = presentation.embedded_sounds().unwrap().unwrap();
    assert_eq!(sounds.sounds.len(), 1);
    assert_eq!(sounds.sounds[0].name, "Action tone");
    assert_eq!(sounds.sounds[0].data, minimal_wave());

    assert!(writer.remove_embedded_sound(sound_id));
    assert_eq!(writer.embedded_sound_count(), 0);
    assert!(
        write(&mut writer).is_err(),
        "removing a referenced resource must not emit a dangling ID"
    );
}

#[test]
fn missing_invalid_and_linked_sound_resources_fail_before_output() {
    let mut writer = Builder::new();
    assert!(writer.add_embedded_sound("Not audio", vec![0; 12]).is_err());
    assert_eq!(
        writer.embedded_sound_count(),
        0,
        "failed registration must not mutate the registry"
    );
    let slide = writer.add_slide().unwrap();
    writer
        .add_textbox(slide, 10, 10, 240, 40, "Bad sound")
        .unwrap();
    let interaction = Interaction::new(
        InteractionTrigger::Click,
        InteractionAction::NoAction,
        InteractionLinkTarget::Nil,
    )
    .with_sound_reference(NonZeroU32::new(99).unwrap());
    writer
        .set_last_shape_interaction(slide, interaction)
        .unwrap();
    assert!(write(&mut writer).is_err());

    let valid = Interaction::new(
        InteractionTrigger::Click,
        InteractionAction::NoAction,
        InteractionLinkTarget::Nil,
    )
    .with_builtin_sound(BuiltinSound::Chime);
    writer.set_last_shape_interaction(slide, valid).unwrap();
    let mut invalid = AnimationInfo::new();
    invalid.sound = Some(AnimationSound::embedded("Not audio", vec![0; 12], 42));
    writer.set_shape_animation(slide, 0, invalid).unwrap();
    assert!(write(&mut writer).is_err());

    let mut linked = AnimationInfo::new();
    linked.sound = Some(AnimationSound::linked(
        "External",
        "https://example.invalid/sound.wav",
        42,
    ));
    writer.set_shape_animation(slide, 0, linked).unwrap();
    assert!(write(&mut writer).is_err());

    writer
        .set_shape_animation(slide, 0, AnimationInfo::new())
        .unwrap();
    assert!(write(&mut writer).is_ok());
}

#[test]
fn sounds_follow_the_text_environment() {
    const ENVIRONMENT: u16 = 1010;
    const SOUND_COLLECTION: u16 = 2020;

    let mut writer = Builder::new();
    let slide = writer.add_slide().unwrap();
    writer
        .add_textbox(slide, 10, 10, 240, 40, "Silent")
        .unwrap();
    let silent = document_child_types(write(&mut writer).unwrap());
    assert!(!silent.contains(&SOUND_COLLECTION));

    let sound = writer
        .add_embedded_sound("Custom tone", minimal_wave())
        .unwrap();
    writer
        .set_last_shape_interaction(
            slide,
            Interaction::new(
                InteractionTrigger::Click,
                InteractionAction::NoAction,
                InteractionLinkTarget::Nil,
            )
            .with_sound_reference(sound),
        )
        .unwrap();
    let mut sounding = document_child_types(write(&mut writer).unwrap());
    let position = sounding
        .iter()
        .position(|kind| *kind == SOUND_COLLECTION)
        .unwrap();
    assert_eq!(sounding[position - 1], ENVIRONMENT);
    sounding.remove(position);
    assert_eq!(sounding, silent);
}

#[test]
fn shared_media_keeps_writer_ids_and_precedes_the_environment() {
    use litchi_ppt::external_media::{EmbeddedWav, Media, Object};

    let mut writer = Builder::new();
    let slide = writer.add_slide().unwrap();
    let sound = writer
        .add_embedded_sound("tone.wav", minimal_wave())
        .unwrap();
    for x in [10, 70] {
        let object = Object::EmbeddedWav(EmbeddedWav {
            media: Media {
                id: 1,
                loop_playback: false,
                rewind_after_playing: false,
                narration: false,
                unused: [0, 0],
            },
            sound_id: Some(sound.get()),
            duration_ms: 0,
        });
        writer
            .add_external_media(slide, x, 10, 40, 40, object)
            .unwrap();
    }
    let first = write(&mut writer).unwrap();
    assert_eq!(first, write(&mut writer).unwrap());
    // DocumentAtom, ExObjList, Environment, SoundCollection, PPDrawingGroup.
    assert_eq!(
        &document_child_types(first)[..5],
        &[1001, 1033, 1010, 2020, 1035]
    );
}

#[test]
fn sound_budget_counts_the_document_and_every_shared_frame() {
    let mut writer = Builder::new();
    writer.add_slide().unwrap();
    let n = 64 * 1024 * 1024;
    let waves = [(n, 1), (n, 1), (n, 1), (n - 128, 1), (n - 1232, 2)];
    assert_eq!(writer.fitting_waves(&waves).unwrap(), 3);
    let bytes = write(&mut writer).unwrap();
    let mut ole = OleFile::open(Cursor::new(bytes), OleFileLimits::default()).unwrap();
    let stream = ole.open_stream(&["PowerPoint Document"]).unwrap();
    let base = 8 + u32::from_le_bytes(stream[4..8].try_into().unwrap()) as usize;
    let last = n - base - 40 - 4 * (68 + 40);
    let mut exact = [(n, 1), (n, 1), (n, 1), (last, 1)];
    assert_eq!(writer.fitting_waves(&exact).unwrap(), 4);
    exact[3].1 += 1;
    assert_eq!(writer.fitting_waves(&exact).unwrap(), 3);
}
