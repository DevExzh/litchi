use super::*;

fn assert_settings(src: &[u8], slide: usize, frame: &str, settings: &[&str]) {
    let ppt = convert_ok(src, FileFormat::Ppt, "audio settings");
    let losses: Vec<_> = ppt
        .report
        .findings_in(Category::Media)
        .map(ToString::to_string)
        .filter(|s| s.contains(frame))
        .collect();
    assert_eq!(losses.len(), 1, "{losses:?}");
    assert!(losses[0].contains(&format!("slide: {slide}")), "{losses:?}");
    for setting in settings {
        assert!(
            losses[0].contains(setting),
            "{setting} missing in {losses:?}"
        );
    }
    let pres = litchi_ppt::Package::from_bytes(&ppt.output)
        .unwrap()
        .presentation()
        .unwrap();
    let sounds = pres.embedded_sounds().unwrap().unwrap();
    for data in wave_parts(src) {
        assert!(sounds.sounds.iter().any(|sound| sound.data == data));
    }
    assert!(
        matches!(convert(src,FileFormat::Ppt,&Options::new().on_loss(OnLoss::Fail)),
        Err(Error::LossRefused{finding}) if finding.category==Category::Media && finding.to_string().contains(frame))
    );
}

#[test]
fn trim_fades_and_bookmarks_are_named_on_the_affected_frame_only() {
    let mut frame = audio(2, WAV, None);
    frame.name = Some("Opening".into());
    let src = authored(vec![frame, audio(3, WAV, None)]);
    let edited = rewrite_slide(&src, |xml| {
        let start = xml.find("<p14:media ").unwrap();
        let end = start + xml[start..].find("/>").unwrap();
        format!(
            r#"{}><p14:trim st="275" end="900"/><p14:fade in="10" out="15"/><p14:bmkLst><p14:bmk name="Cue" time="560"/></p14:bmkLst></p14:media>{}"#,
            &xml[..end],
            &xml[end + 2..]
        )
    });
    assert_settings(
        &edited,
        0,
        "Opening",
        &["trimStart", "trimEnd", "fadeIn", "fadeOut", "bookmarks"],
    );
    let ppt = convert_ok(&edited, FileFormat::Ppt, "settings");
    assert_eq!(ppt.report.findings_in(Category::Media).count(), 1);
    assert_eq!(
        ppt.output,
        convert_ok(&src, FileFormat::Ppt, "plain frames").output
    );
}

#[test]
fn office_audio_timing_reports_the_frame_and_all_playback_settings() {
    assert_settings(
        &fixture("powerpoint-media-objects.pptx"),
        2,
        "tone.wav",
        &["autoPlay", "volume", "loop", "numSld", "showWhenStopped"],
    );
}

#[test]
fn frame_metadata_and_timing_share_one_finding_per_shape() {
    let mut lead = audio(2, WAV, None);
    lead.name = Some("Lead".into());
    let mut echo = audio(3, WAV, None);
    echo.name = Some("Echo".into());
    let src = rewrite_slide(&authored(vec![lead, echo]), |xml| {
        let start = xml.find("<p14:media ").unwrap();
        let end = start + xml[start..].find("/>").unwrap();
        let xml = format!(
            r#"{}><p14:trim st="100"/></p14:media>{}"#,
            &xml[..end],
            &xml[end + 2..]
        );
        xml.replace("</p:sld>", r#"<p:timing><p:tnLst>
        <p:audio><p:cMediaNode mute="1"><p:cTn id="1" repeatDur="5000"/><p:tgtEl><p:spTgt spid="3"/></p:tgtEl></p:cMediaNode></p:audio>
        <p:audio isNarration="1"><p:cMediaNode vol="45000"><p:cTn id="2"/><p:tgtEl><p:spTgt spid="2"/></p:tgtEl></p:cMediaNode></p:audio>
        </p:tnLst></p:timing></p:sld>"#)
    });
    let ppt = convert_ok(&src, FileFormat::Ppt, "timing and trim");
    let losses: Vec<_> = ppt
        .report
        .findings_in(Category::Media)
        .map(ToString::to_string)
        .collect();
    assert_eq!(losses.len(), 2);
    for (i, keys) in [
        (0, &["Lead", "volume", "trimStart", "narration"][..]),
        (1, &["Echo", "mute", "loop"][..]),
    ] {
        for key in keys {
            assert!(
                losses[i].contains(key) && !losses[1 - i].contains(key),
                "{losses:?}"
            );
        }
    }
}
