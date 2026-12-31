//! Unreferenced media and attachment storage must be gone from earlier saves.
use super::{BatchItem, File, MODES, Props, WAV, add, blank, source};
use litchi_ops::{Key, NewNode};

fn stream(file: &File) -> Vec<u8> {
    let bytes = file.to_bytes().unwrap();
    litchi_cfb::OleFile::open_slice(&bytes, Default::default())
        .unwrap()
        .open_stream(&["PowerPoint Document"])
        .unwrap()
}

fn copies(file: &File, marker: &[u8]) -> usize {
    stream(file)
        .windows(marker.len())
        .filter(|w| *w == marker)
        .count()
}

#[test]
fn shared_sample_survives_until_its_last_slide_is_gone() {
    let src = source();
    let first = blank()
        .add(
            "/",
            NewNode::wire("slide").prop(Key::wire("duplicateFrom"), 1i64),
        )
        .unwrap()
        .file;
    let a = add("audio", &src);
    let mut b = add("audio", &src);
    b.parent = Some("/slide[2]".into());
    let marker = &WAV[512..608];
    for mode in MODES {
        let added = first.batch([&a, &b], mode).unwrap();
        let file = added
            .file()
            .set("/slide[1]/audio[1]", Props::from_wire([("loop", "false")]))
            .unwrap();
        let one = file.remove("/slide[1]").unwrap();
        let reader = litchi_ppt::Package::from_bytes(&one.to_bytes().unwrap())
            .unwrap()
            .presentation()
            .unwrap();
        let inventory = reader.sound_inventory().unwrap().unwrap();
        assert_eq!(inventory.sounds.len(), 1);
        assert!(inventory.sounds[0].data == WAV);
        let mut remove = BatchItem::new("remove");
        remove.path = Some("/slide[1]/audio[1]".into());
        let gone = one.apply(remove).unwrap();
        assert_eq!(copies(gone.file(), marker), 0);
        assert!(gone.value().warnings.is_empty());
        let undo = gone.patch().inverse().apply(gone.file()).unwrap();
        assert!(undo.to_bytes().unwrap() == one.to_bytes().unwrap());
        assert!(
            gone.patch().apply(&undo).unwrap().to_bytes().unwrap()
                == gone.file().to_bytes().unwrap()
        );
    }
}

fn stored(file: &File) -> Vec<u8> {
    let view = litchi_ppt::Package::from_bytes(&file.to_bytes().unwrap())
        .unwrap()
        .presentation()
        .unwrap();
    let id = view.ole_objects().unwrap().unwrap().objects[0].persist_id();
    view.ole_storage(id)
        .unwrap()
        .unwrap()
        .stored_bytes()
        .to_vec()
}

#[test]
fn replacing_and_removing_stored_files_clears_only_old_payloads() {
    const SOURCE: &[u8] =
        include_bytes!("../../../../test-data/poi/test-data/slideshow/testPPT_oleWorkbook.ppt");
    let file = litchi_ops::open_bytes(SOURCE.to_vec()).unwrap();
    let path = "/slide[2]/ole[1]";
    let old = stored(&file);
    let mut replace = BatchItem::new("set");
    replace.path = Some(path.into());
    replace.props = Some(Props::from_wire([(
        "src",
        "data:text/plain;base64,TGl0Y2hp",
    )]));
    let changed = file.apply(&replace).unwrap();
    let new = stored(changed.file());
    assert_eq!(copies(changed.file(), &old), 0);
    assert_eq!(copies(changed.file(), &new), 1);
    assert!(
        changed
            .value()
            .warnings
            .iter()
            .any(|w| w.to_string().contains("preview"))
    );
    assert!(
        changed
            .patch()
            .inverse()
            .apply(changed.file())
            .unwrap()
            .to_bytes()
            .unwrap()
            == SOURCE
    );
    let mut remove = BatchItem::new("remove");
    remove.path = Some(path.into());
    for mode in MODES {
        let result = file.batch([&replace, &remove], mode).unwrap();
        for data in [&old, &new] {
            assert_eq!(copies(result.file(), data), 0)
        }
        assert!(
            result
                .patch()
                .inverse()
                .apply(result.file())
                .unwrap()
                .to_bytes()
                .unwrap()
                == SOURCE
        );
    }
}

#[test]
fn replaced_wave_is_absent_after_further_edits() {
    let file = litchi_ops::open_bytes(super::SOUND.to_vec()).unwrap();
    let replaced = file
        .set(super::CLIP, Props::from_wire([("src", source())]))
        .unwrap();
    let final_deck = replaced
        .set(super::CLIP, Props::from_wire([("loop", "true")]))
        .unwrap();
    let previous = include_bytes!("../../../../test-data/poi/test-data/slideshow/ringin.wav");
    assert_eq!(copies(&final_deck, &previous[44..140]), 0);
    assert!(copies(&final_deck, &WAV[512..608]) > 0);
}

#[cfg(feature = "encryption")]
#[test]
fn password_protected_presentations_still_require_encrypted_publication() {
    use litchi_ppt::{Builder, external_media::*};
    let mut writer = Builder::new();
    let slide = writer.add_slide().unwrap();
    let sound = writer
        .add_embedded_sound("sound.wav", WAV.to_vec())
        .unwrap();
    writer
        .add_external_media(
            slide,
            50,
            50,
            120,
            120,
            Object::EmbeddedWav(EmbeddedWav {
                media: Media {
                    id: 1,
                    loop_playback: false,
                    rewind_after_playing: false,
                    narration: false,
                    unused: [0; 2],
                },
                sound_id: Some(sound.get()),
                duration_ms: 2000,
            }),
        )
        .unwrap();
    writer
        .set_password(
            "secret",
            litchi_ppt::EncryptionProfile::CryptoApiRc4 { key_bits: 128 },
        )
        .unwrap();
    writer.set_encryption_entropy(litchi_ppt::EncryptionEntropy::from_bytes([7; 16], [9; 16]));
    let bytes = writer.build().unwrap().to_encrypted_bytes().unwrap();
    let File::Locked(locked) = litchi_ops::open_bytes(bytes.clone()).unwrap() else {
        panic!("expected a locked presentation")
    };
    let unlocked = locked
        .unlock(litchi_ops::Password::new("secret".into()))
        .unwrap();
    assert_eq!(
        unlocked.remove(super::CLIP).unwrap_err().code(),
        super::Code::DocumentProtected
    );
    assert_eq!(
        unlocked
            .set(super::CLIP, Props::from_wire([("src", "file.mp3")]))
            .unwrap_err()
            .code(),
        super::Code::DocumentProtected
    );
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("deck.ppt");
    std::fs::write(&path, &bytes).unwrap();
    assert_eq!(
        unlocked.save_as(&path).unwrap_err().code(),
        super::Code::DocumentProtected
    );
    assert!(std::fs::read(path).unwrap() == bytes);
}
