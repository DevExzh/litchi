use super::*;

#[test]
fn reject_incomplete_audio_frames_and_invalid_format_extensions() {
    let mut odd = WAV.to_vec();
    odd.extend_from_slice(&[1, 0]);
    odd[4] += 2;
    odd[40] = 3;
    let mut short = WAV.to_vec();
    short[20..22].copy_from_slice(&0xfffe_u16.to_le_bytes());
    let mut extension = WAV.to_vec();
    extension.splice(36..36, [255, 255]);
    extension[4] += 2;
    extension[16] += 2;
    let mut float = WAV.to_vec();
    float[20] = 3;
    for bytes in [odd, short, extension, float] {
        let src = authored(vec![audio(2, &bytes, None)]);
        let ppt = convert_ok(&src, FileFormat::Ppt, "malformed audio");
        assert_eq!(ppt.report.converted(Category::Media), 0);
        assert!(
            matches!(convert(&src,FileFormat::Ppt,&Options::new().on_loss(OnLoss::Fail)),Err(Error::LossRefused {finding}) if finding.category == Category::Media)
        );
    }
}

#[test]
fn malformed_binary_wave_is_not_republished() {
    let mut ppt = convert_ok(
        &authored(vec![audio(2, WAV, None)]),
        FileFormat::Ppt,
        "valid audio",
    )
    .output;
    let at = ppt.windows(WAV.len()).position(|w| w == WAV).unwrap();
    ppt[at + 4] = 4;
    let result = convert_ok(&ppt, FileFormat::Pptx, "damaged audio");
    assert!(wave_parts(&result.output).is_empty());
    assert!(
        result
            .report
            .findings_in(Category::Media)
            .any(|f| f.severity == Severity::Dropped && f.to_string().contains("media.wav"))
    );
    assert!(matches!(
        convert(
            &ppt,
            FileFormat::Pptx,
            &Options::new().on_loss(OnLoss::Fail)
        ),
        Err(Error::LossRefused { .. })
    ));
}

fn with_format(code: u16, extra: &[u8]) -> Vec<u8> {
    let mut bytes = WAV.to_vec();
    bytes[20..22].copy_from_slice(&code.to_le_bytes());
    bytes.splice(36..36, extra.iter().copied());
    bytes[4] += extra.len() as u8;
    bytes[16] += extra.len() as u8;
    bytes
}

fn binary_wave(bytes: &[u8]) -> Vec<u8> {
    let mut valid = WAV.to_vec();
    valid.resize(bytes.len(), 0);
    valid[4] = (bytes.len() - 8) as u8;
    valid[40] = (bytes.len() - 44) as u8;
    let mut ppt = convert_ok(
        &authored(vec![audio(2, &valid, None)]),
        FileFormat::Ppt,
        "valid audio",
    )
    .output;
    let at = ppt.windows(valid.len()).position(|w| w == valid).unwrap();
    ppt[at..at + valid.len()].copy_from_slice(bytes);
    ppt
}

#[test]
fn fixed_width_formats_require_complete_frames_in_both_directions() {
    let ext = with_format(
        0xfffe,
        &[
            22, 0, 16, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 16, 0, 128, 0, 0, 170, 0, 56, 155, 113,
        ],
    );
    let mut invalid = Vec::new();
    for (offset, value) in [(38, 25), (40, 3), (59, 0)] {
        let mut bad = ext.clone();
        bad[offset] = value;
        invalid.push(bad);
    }
    let mut valid = vec![ext];
    for codec in [6, 7] {
        let mut stereo = with_format(codec, &[0, 0]);
        stereo[22] = 2;
        stereo[34] = 8;
        valid.push(stereo.clone());
        stereo[42] = 1;
        invalid.push(stereo);
    }
    for data in valid {
        round_trip(&authored(vec![audio(2, &data, None)]), 1);
    }
    for data in invalid {
        for (src, to) in [
            (binary_wave(&data), FileFormat::Pptx),
            (authored(vec![audio(2, &data, None)]), FileFormat::Ppt),
        ] {
            let result = convert_ok(&src, to, "bad frame");
            assert!(
                result
                    .report
                    .findings_in(Category::Media)
                    .any(|f| f.severity == Severity::Dropped)
            );
            assert!(matches!(
                convert(&src, to, &Options::new().on_loss(OnLoss::Fail)),
                Err(Error::LossRefused { .. })
            ));
        }
    }
}

#[test]
fn unrecognized_encoding_keeps_the_container_with_a_finding() {
    let data = with_format(85, &[]);
    let ppt = convert_ok(
        &authored(vec![audio(2, &data, None)]),
        FileFormat::Ppt,
        "unknown encoding",
    );
    let back = convert_ok(&ppt.output, FileFormat::Pptx, "read unknown encoding");
    assert_eq!(wave_parts(&back.output), [data]);
    for report in [ppt.report, back.report] {
        assert!(
            report
                .findings_in(Category::Media)
                .any(|f| f.severity == Severity::Degraded && f.to_string().contains("WAV"))
        );
    }
}

#[test]
fn a_damaged_sound_does_not_hide_its_neighbours() {
    use litchi_convert::{Location, ShapeContainer};
    use litchi_ppt::external_media::{EmbeddedWav, Media, Object};

    let mut builder = litchi_ppt::writer::Builder::new();
    for (i, name) in ["intro.wav", "chime.wav", "outro.wav"]
        .into_iter()
        .enumerate()
    {
        let slide = builder.add_slide().unwrap();
        let mut bytes = WAV.to_vec();
        bytes[44] = i as u8;
        let sound_id = builder.add_embedded_sound(name, bytes).unwrap();
        let frame = Object::EmbeddedWav(EmbeddedWav {
            media: Media {
                id: 1,
                loop_playback: false,
                rewind_after_playing: false,
                narration: false,
                unused: [0; 2],
            },
            sound_id: Some(sound_id.get()),
            duration_ms: 0,
        });
        builder
            .add_external_media(slide, 10, 10, 50, 50, frame)
            .unwrap();
    }
    let original = builder.build().unwrap().to_bytes().unwrap();
    let at = original.windows(WAV.len()).position(|w| w == WAV).unwrap();
    for (byte, value) in [(0, 0), (4, 3), (4, 39)] {
        let mut ppt = original.clone();
        ppt[at + byte] = value;
        let result = convert_ok(&ppt, FileFormat::Pptx, "damaged middle sound");
        let mut parts = wave_parts(&result.output);
        parts.sort();
        assert_eq!(parts.len(), 2);
        for (part, value) in parts.iter().zip([0, 2]) {
            let mut expected = WAV.to_vec();
            expected[44] = value;
            assert_eq!(part, &expected);
        }
        let mut losses = result.report.findings_in(Category::Media);
        let dropped = losses.next().unwrap();
        assert_eq!(dropped.severity, Severity::Dropped);
        assert!(dropped.to_string().contains("chime.wav"));
        assert!(matches!(
            dropped.location,
            Location::Shape {
                container: ShapeContainer::Slide(1),
                ..
            }
        ));
        assert!(losses.next().is_none());
        let pres = litchi_ppt::Package::from_bytes(&ppt)
            .unwrap()
            .presentation()
            .unwrap();
        assert_eq!(pres.external_media().unwrap().unwrap().objects.len(), 3);
        let inventory = pres.sound_inventory().unwrap().unwrap();
        assert_eq!(inventory.sounds.len(), 3);
        assert_eq!(inventory.sounds[1].name, "chime.wav");
        assert_eq!(inventory.sounds[1].data, &ppt[at..at + WAV.len()]);
        if byte == 4 {
            assert_eq!(pres.embedded_sounds().unwrap().unwrap(), inventory);
        }
        assert!(matches!(
            convert(&ppt, FileFormat::Pptx, &Options::new().on_loss(OnLoss::Fail)),
            Err(Error::LossRefused { finding }) if finding.location == dropped.location
                && finding.to_string().contains("chime.wav")
        ));
        let report = litchi_ppt::validate_source(
            std::sync::Arc::new(litchi_core::OwnedSource::new(ppt)),
            litchi_ppt::validation::Limits::default(),
        )
        .unwrap();
        assert!(
            report
                .issues()
                .iter()
                .any(|issue| issue.code() == "ppt.record.sound_invalid")
        );
    }
}

#[test]
fn g711_requires_eight_bits_per_channel_and_consistent_rates() {
    for codec in [6, 7] {
        let mut stereo = with_format(codec, &[0, 0]);
        stereo[22] = 2;
        stereo[34] = 8;
        for (at, wrong) in [(32, 1), (34, 16), (28, 1)] {
            let mut data = stereo.clone();
            data[at] = wrong;
            let mut frame = audio(2, &data, None);
            frame.name = Some("Chime".into());
            for (src, to, name) in [
                (binary_wave(&data), FileFormat::Pptx, "media.wav"),
                (authored(vec![frame]), FileFormat::Ppt, "Chime"),
            ] {
                let result = convert_ok(&src, to, "invalid G.711 header");
                assert_eq!(result.report.converted(Category::Media), 0);
                assert!(
                    result
                        .report
                        .findings_in(Category::Media)
                        .any(|f| f.severity == Severity::Dropped && f.to_string().contains(name))
                );
                let strict = convert(&src, to, &Options::new().on_loss(OnLoss::Fail));
                assert!(matches!(strict, Err(Error::LossRefused { finding })
                    if finding.category == Category::Media && finding.to_string().contains(name)));
            }
        }
    }
}

#[test]
fn valid_riff_boundaries_preserve_the_entire_media_blob() {
    for (size, trailer) in [(38, 1), (38, 2), (38, 1000), (0, 0), (u32::MAX, 0)] {
        let mut data = WAV.to_vec();
        data[4..8].copy_from_slice(&size.to_le_bytes());
        data.resize(data.len() + trailer, 0xab);
        round_trip(&authored(vec![audio(2, &data, None)]), 1);
    }
}

#[test]
fn invalid_riff_bounds_are_losses_in_both_directions() {
    for size in [1, 2, 3, 39] {
        let mut data = WAV.to_vec();
        data[4] = size;
        for (src, to) in [
            (binary_wave(&data), FileFormat::Pptx),
            (authored(vec![audio(2, &data, None)]), FileFormat::Ppt),
        ] {
            let strict = convert(&src, to, &Options::new().on_loss(OnLoss::Fail));
            assert!(
                matches!(strict, Err(Error::LossRefused { finding }) if finding.category == Category::Media)
            );
        }
    }
}
