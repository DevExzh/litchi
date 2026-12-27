use super::*;

#[test]
fn unsupported_picture_markup_does_not_hide_other_audio() {
    let original = authored(vec![
        audio(2, &[], Some("https://example.invalid/l.wav")),
        audio(3, WAV, None),
    ]);
    for (old, new) in [
        ("<a:audioFile ", r#"<a:audioFile contentType="audio/wav" "#),
        ("<p:blipFill>", r#"<p:blipFill><a:blip r:link="rId99"/>"#),
    ] {
        let src = rewrite_slide(&original, |xml| xml.replacen(old, new, 1));
        let package = litchi_pptx::Package::from_bytes(&src).unwrap();
        let uri = litchi_opc::PackURI::new("/ppt/slides/slide1.xml").unwrap();
        assert!(litchi_pptx::media_parts::load(package.opc().unwrap(), &uri).is_err());
        let deck = authoring::read(&package).unwrap();
        assert!(
            matches!(&deck.slides[0].shapes[1].kind,ShapeKind::Opaque{payload:Some(payload),..} if payload.bytes==WAV)
        );
        round_trip(&src, 1);
    }
}

#[test]
fn invalid_anchor_does_not_register_an_unused_sound() {
    for (x, y) in [(i32::MAX, 0), (0, i32::MAX), (52000000, 0)] {
        let mut bad = audio(2, WAV, None);
        let frame = bad.xfrm.as_mut().unwrap();
        frame.x = i64::from(x);
        frame.y = i64::from(y);
        let src = authored(vec![bad]);
        let ppt = convert_ok(&src, FileFormat::Ppt, "bad position");
        assert_eq!(ppt.report.converted(Category::Media), 0);
        assert_eq!(ppt.report.findings_in(Category::Media).count(), 1);
        let pres = litchi_ppt::Package::from_bytes(&ppt.output)
            .unwrap()
            .presentation()
            .unwrap();
        assert!(pres.embedded_sounds().unwrap().is_none());
    }
}

#[test]
fn media_click_and_reference_survive_an_office_rectangle() {
    let mut ppt = convert_ok(
        &authored(vec![audio(2, WAV, None)]),
        FileFormat::Ppt,
        "frame",
    )
    .output;
    // PowerPoint can change the picture-frame Sp record to a rectangle on save.
    let at = ppt
        .windows(8)
        .position(|w| w == [0xb2, 4, 10, 0xf0, 8, 0, 0, 0])
        .unwrap();
    ppt[at..at + 2].copy_from_slice(&0x12_u16.to_le_bytes());
    let back = convert_ok(&ppt, FileFormat::Pptx, "resaved");
    assert_eq!(wave_parts(&back.output), [WAV]);
    assert!(slide_xml(&back.output, 1).contains("ppaction://media"));
}

#[test]
fn named_media_findings_follow_source_shape_indices() {
    let text = Shape::new(2, ShapeKind::Shape { text_box: true });
    let mut shapes = vec![
        text,
        audio(3, &[], Some("https://example.invalid/link.wav")),
        audio(4, b"bad", None),
        audio(5, WAV, None),
    ];
    for (shape, name) in shapes
        .iter_mut()
        .zip(["Text", "Linked", "Broken", "Working"])
    {
        shape.name = Some(name.into());
    }
    let ppt = convert_ok(&authored(shapes), FileFormat::Ppt, "named losses");
    let losses: Vec<_> = ppt
        .report
        .findings_in(Category::Media)
        .map(ToString::to_string)
        .collect();
    assert_eq!(losses.len(), 2);
    for (i, name) in [(1, "Linked"), (2, "Broken")] {
        assert!(
            losses
                .iter()
                .any(|l| l.contains(name) && l.contains(&format!("index: {i}"))),
            "{losses:?}"
        );
    }
}

#[test]
fn native_wave_element_preserves_the_audio() {
    let src = authored(vec![audio(2, WAV, None)]);
    let input = rewrite_slide(&src, |xml| {
        let start = xml.find("<a:audioFile").unwrap();
        let end = xml[start..].find("</p:nvPr>").unwrap() + start;
        let audio = xml[start..]
            .split_once("/>")
            .unwrap()
            .0
            .replace("audioFile r:link", "wavAudioFile r:embed");
        format!("{}{audio}/>{}", &xml[..start], &xml[end..])
    });
    round_trip(&input, 1);
}

#[test]
fn an_unresolved_video_keeps_its_poster() {
    let original = fixture("powerpoint-media-objects.pptx");
    let package = litchi_pptx::Package::from_bytes(&original).unwrap();
    let mut deck = authoring::read(&package).unwrap();
    let video = deck.slides[1]
        .shapes
        .iter_mut()
        .find_map(|shape| {
            if let ShapeKind::Opaque {
                what: Opaque::Media,
                payload,
                fallback: Some(_),
            } = &mut shape.kind
            {
                Some(payload)
            } else {
                None
            }
        })
        .unwrap();
    *video = Some(OpaquePayload {
        content_type: "video/mpeg".into(),
        bytes: Vec::new(),
        media_kind: Some(MediaKind::Video),
        target: Some("https://example.invalid/movie.mpg".into()),
    });
    let src = authoring::write(&deck).unwrap().to_bytes().unwrap();
    let ppt = convert_ok(&src, FileFormat::Ppt, "linked movie");
    let back = convert_ok(&ppt.output, FileFormat::Pptx, "poster");
    assert!(slide_xml(&back.output, 2).contains("<a:blip r:embed="));
}

#[test]
fn shared_frames_and_long_slide_text_do_not_exhaust_the_attribute_budget() {
    let single = authored(vec![audio(2, WAV, None)]);
    for (count, text_len) in [(70, 0), (1, 66000)] {
        let src = rewrite_slide(&single, |xml| {
            let pic = &xml[xml.find("<p:pic>").unwrap()..xml.find("</p:pic>").unwrap() + 8];
            let mut frames = String::new();
            for id in 2..count + 2 {
                frames.push_str(&pic.replacen("id=\"2\"", &format!("id=\"{id}\""), 1));
            }
            frames.push_str(&format!(r#"<p:sp><p:nvSpPr><p:cNvPr id="100" name="Text"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:p><a:r><a:t>{}</a:t></a:r></a:p></p:txBody></p:sp>"#,"X".repeat(text_len)));
            xml.replace(pic, &frames)
        });
        round_trip(&src, count);
        let ppt = convert_ok(&src, FileFormat::Ppt, "shared frames");
        let back = convert_ok(&ppt.output, FileFormat::Pptx, "reimport");
        round_trip(&back.output, count);
    }
}
