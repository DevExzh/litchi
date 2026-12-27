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
