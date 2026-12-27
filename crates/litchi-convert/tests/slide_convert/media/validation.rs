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
