use super::{FileFormat, Options, convert, convert_ok, fixture};

#[test]
fn authored_audio_media_keeps_payload_through_legacy_ppt() {
    let mut audio = litchi_pptx::authoring::Shape::new(
        11,
        litchi_pptx::authoring::ShapeKind::Opaque {
            what: litchi_pptx::authoring::Opaque::Media,
            fallback: None,
            payload: Some(litchi_pptx::authoring::OpaquePayload {
                content_type: "audio/wav".into(),
                bytes: vec![
                    b'R', b'I', b'F', b'F', 36, 0, 0, 0, b'W', b'A', b'V', b'E', b'f', b'm', b't',
                    b' ', 16, 0, 0, 0, 1, 0, 1, 0, 0x40, 0x1f, 0, 0, 0x80, 0x3e, 0, 0, 2, 0, 16, 0,
                    b'd', b'a', b't', b'a', 0, 0, 0, 0,
                ],
                media_kind: Some(litchi_pptx::authoring::MediaKind::Audio),
                target: Some("/ppt/media/input.wav".into()),
            }),
        },
    );
    audio.xfrm = Some(litchi_pptx::authoring::Xfrm {
        x: 914_400,
        y: 914_400,
        cx: 1_828_800,
        cy: 914_400,
        ..litchi_pptx::authoring::Xfrm::default()
    });
    let deck = litchi_pptx::authoring::Deck {
        width: 9_144_000,
        height: 6_858_000,
        slides: vec![litchi_pptx::authoring::Slide::new(vec![audio])],
        ..litchi_pptx::authoring::Deck::default()
    };
    let source = litchi_pptx::authoring::write(&deck)
        .expect("author PPTX")
        .to_bytes()
        .expect("PPTX bytes");
    let converted = convert(&source, FileFormat::Ppt, &Options::new()).expect("PPT output");
    assert_eq!(embedded_waves(&converted.output), 1);
}

#[test]
fn wave_audio_that_powerpoint_saved_reaches_legacy_ppt() {
    // PowerPoint declares WAV parts as `audio/x-wav`.
    let source = fixture("powerpoint-media-objects.pptx");
    let converted = convert_ok(&source, FileFormat::Ppt, "wave-audio");
    assert_eq!(embedded_waves(&converted.output), 1);
}

/// Embedded WAV objects of a PPT that name a sound.
fn embedded_waves(ppt: &[u8]) -> usize {
    litchi_ppt::Package::from_bytes(ppt)
        .expect("open PPT")
        .presentation()
        .expect("presentation")
        .external_media()
        .expect("media")
        .expect("media collection")
        .objects
        .iter()
        .filter(|object| {
            matches!(object, litchi_ppt::external_media::Object::EmbeddedWav(value)
                if value.sound_id.is_some())
        })
        .count()
}
