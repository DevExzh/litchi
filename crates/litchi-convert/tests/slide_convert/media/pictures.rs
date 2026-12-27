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
