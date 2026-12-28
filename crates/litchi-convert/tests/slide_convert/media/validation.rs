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
