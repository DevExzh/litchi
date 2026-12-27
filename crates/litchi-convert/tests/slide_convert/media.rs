//! Embedded audio in presentations with shared, missing or unusable media.

use super::{Category, Error, FileFormat, OnLoss, Options, Severity, convert, convert_ok, fixture};
use litchi_pptx::authoring::{
    self, Deck, MediaKind, Opaque, OpaquePayload, Shape, ShapeKind, Slide, Xfrm,
};

const WAV: &[u8] = b"RIFF\x26\0\0\0WAVEfmt \x10\0\0\0\x01\0\x01\0\x40\x1f\0\0\x80\x3e\0\0\x02\0\x10\0data\x02\0\0\0\x01\x02";

fn audio(id: u32, data: &[u8], link: Option<&str>) -> Shape {
    let mut audio = Shape::new(
        id,
        ShapeKind::Opaque {
            what: Opaque::Media,
            fallback: None,
            payload: Some(OpaquePayload {
                content_type: "audio/wav".into(),
                bytes: data.to_vec(),
                media_kind: Some(MediaKind::Audio),
                target: link.map(str::to_owned),
            }),
        },
    );
    audio.xfrm = Some(Xfrm {
        x: 914_400 * i64::from(id),
        y: 914_400,
        cx: 914_400,
        cy: 914_400,
        ..Xfrm::default()
    });
    audio
}

fn authored(shapes: Vec<Shape>) -> Vec<u8> {
    let deck = Deck {
        width: 9_144_000,
        height: 6_858_000,
        slides: vec![Slide::new(shapes)],
        ..Deck::default()
    };
    authoring::write(&deck).unwrap().to_bytes().unwrap()
}

fn wave_parts(pptx: &[u8]) -> Vec<Vec<u8>> {
    let package = litchi_pptx::Package::from_bytes(pptx).unwrap();
    let opc = package.opc().unwrap();
    opc.try_iter_parts()
        .map(Result::unwrap)
        .filter(|part| part.partname().as_str().ends_with(".wav"))
        .map(|part| part.blob().to_vec())
        .collect()
}

fn round_trip(source: &[u8], frames: usize) {
    let original = wave_parts(source);
    assert_eq!(original.len(), 1);
    let ppt = convert_ok(source, FileFormat::Ppt, "write PPT");
    assert_eq!(ppt.report.converted(Category::Media), frames as u64);
    let package = litchi_ppt::Package::from_bytes(&ppt.output).unwrap();
    let presentation = package.presentation().unwrap();
    let objects = presentation.external_media().unwrap().unwrap();
    let sounds = presentation.embedded_sounds().unwrap().unwrap();
    assert_eq!(sounds.sounds.len(), 1);
    assert!(sounds.get(1).unwrap().data == original[0]);
    assert_eq!(
        objects
            .objects
            .iter()
            .filter(|object| {
                matches!(object, litchi_ppt::external_media::Object::EmbeddedWav(value)
                    if value.sound_id == Some(1))
            })
            .count(),
        frames
    );
    let back = convert_ok(&ppt.output, FileFormat::Pptx, "read media frames");
    assert!(wave_parts(&back.output) == original);
    // PowerPoint discards an audioFile without the companion p14:media embed on save.
    let package = litchi_pptx::Package::from_bytes(&back.output).unwrap();
    let opc = package.opc().unwrap();
    let mut embedded = 0;
    for part in opc.try_iter_parts().map(Result::unwrap) {
        if part.partname().as_str().starts_with("/ppt/slides/slide") {
            let media = litchi_pptx::media_parts::load(opc, part.partname()).unwrap();
            for picture in media.pictures {
                assert!(
                    picture
                        .office_extension
                        .unwrap()
                        .embed_relationship_id
                        .is_some()
                );
                assert!(picture.resource.unwrap().data.as_slice() == original[0]);
                embedded += 1;
            }
        }
    }
    assert_eq!(embedded, frames);
}

#[test]
fn authored_audio_media_keeps_payload_through_legacy_ppt() {
    round_trip(&authored(vec![audio(2, WAV, None)]), 1);
}

#[test]
fn wave_audio_that_powerpoint_saved_reaches_legacy_ppt() {
    for name in [
        "powerpoint-media-objects.pptx",
        "powerpoint-modern-media.pptx",
    ] {
        round_trip(&fixture(name), 1);
    }
}

#[test]
fn shared_wave_has_two_frames_and_one_resource() {
    let source = fixture("powerpoint-media-objects.pptx");
    let mut package = litchi_opc::OpcPackage::from_bytes(&source, Default::default()).unwrap();
    let uri = litchi_opc::PackURI::new("/ppt/slides/slide3.xml").unwrap();
    let xml = std::str::from_utf8(package.get_part(&uri).unwrap().blob()).unwrap();
    let picture = &xml[xml.find("<p:pic>").unwrap()..xml.find("</p:pic>").unwrap() + 8];
    let extra = picture.replace("id=\"4\"", "id=\"42\"");
    let xml = xml.replace("</p:spTree>", &format!("{extra}</p:spTree>"));
    package
        .replace_part_payloads(vec![(uri, xml.into_bytes())])
        .unwrap();
    let mut output = Vec::new();
    package.write_to(&mut output).unwrap();
    let source = litchi_pptx::Package::from_bytes(&output).unwrap();
    let (deck, media) = authoring::read_slide_content_with_media(&source).unwrap();
    assert_eq!(
        media
            .parts
            .values()
            .filter(|part| part.starts_with(b"RIFF"))
            .count(),
        1
    );
    let mut references = 0;
    for shape in &deck.slides[2].shapes {
        if let ShapeKind::Opaque {
            what: Opaque::Media,
            payload: Some(payload),
            ..
        } = &shape.kind
        {
            assert!(payload.bytes.is_empty());
            assert!(media.parts[payload.target.as_ref().unwrap()].starts_with(b"RIFF"));
            references += 1;
        }
    }
    assert_eq!(references, 2);
    round_trip(&output, 2);
}

#[test]
fn invalid_and_external_audio_are_individual_media_losses() {
    // A package part name is not a playable movie path in a standalone PPT.
    let mut movie = audio(2, b"RIFF\x04\0\0\0AVI ", None);
    if let ShapeKind::Opaque {
        payload: Some(payload),
        ..
    } = &mut movie.kind
    {
        payload.media_kind = Some(MediaKind::Video);
        payload.content_type = "video/avi".into();
    }
    let mut empty = WAV[..44].to_vec();
    empty[4] = 36;
    empty[40] = 0;
    for bad in [
        movie,
        audio(2, &empty, None),
        audio(2, &[], Some("https://example.invalid/sound.wav")),
        audio(2, &[], None),
        audio(2, b"FORM\0\0\0\x04AIFF", None),
        audio(2, b"RIFF\x04\0\0\0WAVE", None),
        audio(2, &WAV[..45], None),
        audio(2, b"garbage", None),
    ] {
        let source = authored(vec![bad, audio(3, WAV, None)]);
        let ppt = convert_ok(&source, FileFormat::Ppt, "bad media");
        assert_eq!(ppt.report.converted(Category::Media), 1);
        let mut losses = ppt.report.findings_in(Category::Media);
        assert_eq!(losses.next().unwrap().severity, Severity::Dropped);
        assert!(losses.next().is_none());
        let presentation = litchi_ppt::Package::from_bytes(&ppt.output)
            .unwrap()
            .presentation()
            .unwrap();
        assert_eq!(
            presentation
                .external_media()
                .unwrap()
                .unwrap()
                .objects
                .len(),
            1
        );
        assert_eq!(
            presentation
                .embedded_sounds()
                .unwrap()
                .unwrap()
                .get(1)
                .unwrap()
                .data,
            WAV
        );
        assert!(matches!(
            convert(
                &source,
                FileFormat::Ppt,
                &Options::new().on_loss(OnLoss::Fail)
            ),
            Err(Error::LossRefused { finding }) if finding.category == Category::Media
        ));
    }
}

fn slide_xml(input: &[u8], index: usize) -> String {
    let opc = litchi_opc::OpcPackage::from_bytes(input, Default::default()).unwrap();
    let uri = litchi_opc::PackURI::new(format!("/ppt/slides/slide{index}.xml")).unwrap();
    String::from_utf8(opc.get_part(&uri).unwrap().blob().to_vec()).unwrap()
}

#[test]
fn media_frames_keep_the_native_play_action() {
    let ppt = fixture("powerpoint-modern-media.ppt");
    let back = convert_ok(&ppt, FileFormat::Pptx, "native media");
    assert!(slide_xml(&back.output, 3).contains(r#"action="ppaction://media""#));
}

fn rewrite_slide(input: &[u8], edit: impl FnOnce(String) -> String) -> Vec<u8> {
    let mut package = litchi_opc::OpcPackage::from_bytes(input, Default::default()).unwrap();
    let uri = litchi_opc::PackURI::new("/ppt/slides/slide1.xml").unwrap();
    let xml = edit(slide_xml(input, 1));
    package
        .replace_part_payloads(vec![(uri, xml.into_bytes())])
        .unwrap();
    let mut bytes = Vec::new();
    package.write_to(&mut bytes).unwrap();
    bytes
}

#[path = "media/pictures.rs"]
mod pictures;

#[test]
fn wav_frames_keep_their_poster() {
    let src = fixture("powerpoint-media-objects.pptx");
    let ppt = convert_ok(&src, FileFormat::Ppt, "poster");
    let back = convert_ok(&ppt.output, FileFormat::Pptx, "poster");
    assert!(slide_xml(&back.output, 3).contains("<a:blip r:embed="));
}

#[path = "media/validation.rs"]
mod validation;

#[path = "media/placement.rs"]
mod placement;

#[path = "media/actions.rs"]
mod actions;

#[path = "media/limits.rs"]
mod limits;

#[path = "media/playback.rs"]
mod playback;
