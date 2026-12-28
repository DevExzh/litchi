use litchi_ppt::writer::build_sound_collection;
use litchi_ppt::{Record, raw::Reader, sound_collection::Collection};
use std::collections::HashSet;

#[test]
fn parses_poi_sound_fixture_byte_for_byte_when_available() {
    let root = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/poi/test-data/slideshow");
    let ppt = root.join("sound.ppt");
    let wav = root.join("ringin.wav");
    if !ppt.exists() || !wav.exists() {
        return;
    }
    let mut package = Reader::open(ppt).unwrap();
    let presentation = package.presentation().unwrap();
    let collection = presentation.embedded_sounds().unwrap().unwrap();
    let sound = collection
        .sounds
        .iter()
        .find(|sound| sound.name.eq_ignore_ascii_case("ringin.wav"))
        .unwrap();
    assert_eq!(sound.data, std::fs::read(wav).unwrap());
}

#[test]
fn existing_writer_round_trips_through_strict_reader() {
    let mut ids = HashSet::new();
    ids.insert(8);
    let (bytes, mapping) = build_sound_collection(&ids).unwrap();
    let (record, consumed) =
        Record::parse(&bytes, 0, &litchi_ppt::SourceLimits::default()).unwrap();
    assert_eq!(consumed, bytes.len());
    let collection = Collection::parse(&record).unwrap();
    assert_eq!(collection.sounds.len(), 1);
    assert_eq!(collection.sounds[0].id, mapping[&8]);
    assert_eq!(&collection.sounds[0].data[..4], b"RIFF");
}

const TONE: &[u8] = b"RIFF\x26\0\0\0WAVEfmt \x10\0\0\0\x01\0\x01\0\x40\x1f\0\0\x80\x3e\0\0\x02\0\x10\0data\x02\0\0\0\x01\x02";

fn click_deck(sounds: &[&[u8]]) -> Vec<u8> {
    use litchi_ppt::{
        Builder, Interaction, InteractionAction, InteractionLinkTarget, InteractionTrigger,
    };
    let mut builder = Builder::new();
    for (i, data) in sounds.iter().enumerate() {
        let id = builder
            .add_embedded_sound(format!("tone{i}.wav"), data.to_vec())
            .unwrap();
        let slide = builder.add_slide().unwrap();
        builder
            .add_textbox(slide, 20, 20, 100, 30, "Click")
            .unwrap();
        builder
            .set_last_shape_interaction(
                slide,
                Interaction::new(
                    InteractionTrigger::Click,
                    InteractionAction::NoAction,
                    InteractionLinkTarget::Nil,
                )
                .with_sound_reference(id),
            )
            .unwrap();
    }
    // Slide transfer reuses the drawing IDs of a removed slide.
    let spare = builder.add_slide().unwrap();
    builder
        .add_textbox(spare, 20, 20, 100, 30, "Spare")
        .unwrap();
    builder.build().unwrap().to_bytes().unwrap()
}

fn transfer_first(donor: &[u8], target: &[u8]) -> litchi_ppt::Package {
    use litchi_ppt::{Package, package::edit::Position};
    let donor = Package::from_bytes(donor).unwrap();
    let target = Package::from_bytes(target).unwrap();
    let mut remove = target.edit().unwrap();
    let spare = target.presentation().unwrap().slides().unwrap().len() - 1;
    remove.remove_slide(Position::new(spare)).unwrap();
    let target = remove.commit().unwrap().into_package();
    let plan = target.plan_transfer_from(&donor, Position::new(0)).unwrap();
    let mut edit = target.edit().unwrap();
    edit.insert_transfer(Position::new(1), &plan).unwrap();
    edit.commit().unwrap().into_package()
}

fn check_sound(bytes: &[u8], expected: &[u8], damaged: bool) {
    let pres = litchi_ppt::Package::from_bytes(bytes)
        .unwrap()
        .presentation()
        .unwrap();
    assert_eq!(
        pres.sound_inventory().unwrap().unwrap().sounds[0].data,
        expected
    );
    assert_eq!(
        pres.embedded_sounds().unwrap().unwrap().sounds[0].data,
        expected
    );
    pres.validate_interaction_sound_references().unwrap();
    let report = litchi_ppt::validate_source(
        std::sync::Arc::new(litchi_core::OwnedSource::new(bytes.to_vec())),
        litchi_ppt::validation::Limits::default(),
    )
    .unwrap();
    assert_eq!(report.has_errors(), damaged, "{report:?}");
    let transferred = transfer_first(bytes, bytes).presentation().unwrap();
    assert_eq!(transferred.slides().unwrap().len(), 2);
    transferred.validate_interaction_sound_references().unwrap();
    assert_eq!(
        transferred.embedded_sounds().unwrap().unwrap().sounds[0].data,
        expected
    );
}

#[test]
fn wav_trailers_and_streaming_lengths_survive_slide_transfer() {
    for (size, trailer) in [(38, 1), (38, 2), (38, 1000), (0, 0), (u32::MAX, 0)] {
        let mut sound = TONE.to_vec();
        sound[4..8].copy_from_slice(&size.to_le_bytes());
        sound.resize(sound.len() + trailer, 0xab);
        check_sound(&click_deck(&[&sound]), &sound, false);
    }
}

#[test]
fn impossible_riff_sizes_are_readable_but_not_authored() {
    let original = click_deck(&[TONE]);
    let at = original
        .windows(TONE.len())
        .position(|w| w == TONE)
        .unwrap();
    for size in [1_u32, 2, 3, 39] {
        let mut ppt = original.clone();
        ppt[at + 4..at + 8].copy_from_slice(&size.to_le_bytes());
        let data = &ppt[at..at + TONE.len()];
        check_sound(&ppt, data, true);
        assert!(
            litchi_ppt::Builder::new()
                .add_embedded_sound("tone.wav", data.to_vec())
                .is_err()
        );
    }
}

#[test]
fn unrelated_broken_signature_in_either_deck_does_not_block_transfer() {
    let mut second = TONE.to_vec();
    second[44] = 3;
    let intact = click_deck(&[TONE]);
    let mut damaged = click_deck(&[TONE, &second]);
    let at = damaged
        .windows(second.len())
        .position(|w| w == second)
        .unwrap();
    damaged[at] = 0;
    for (from, to) in [(&damaged, &intact), (&intact, &damaged)] {
        let transferred = transfer_first(from, to).presentation().unwrap();
        let sounds = transferred.sound_inventory().unwrap().unwrap();
        let actions = transferred.slides().unwrap()[1]
            .shape_interactions()
            .unwrap();
        let click = &actions[0].interactions[0];
        assert_eq!(sounds.get(click.sound_id).unwrap().data, TONE);
    }
}
