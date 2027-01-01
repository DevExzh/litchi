//! Inline RTF pictures and destinations that only carry their result text.
#![cfg(feature = "rtf")]

use litchi_convert::{Category, FileFormat, Options, Reason, convert};

const PNG: &str = "89504e470d0a1a0a0000000d4948445200000001000000010802000000907753de0000000c49444154789c63606060000000040001f61738550000000049454e44ae426082";

fn targets() -> impl Iterator<Item = FileFormat> {
    [
        FileFormat::Docx,
        FileFormat::Doc,
        #[cfg(feature = "odt")]
        FileFormat::Odt,
    ]
    .into_iter()
}

fn warnings(source: &str, target: FileFormat) -> Vec<&'static str> {
    let out = convert(source.as_bytes(), target, &Options::new()).unwrap();
    out.report
        .findings_in(Category::Images)
        .filter_map(|f| match f.reason {
            Reason::StoryPicture { message } => Some(message),
            _ => None,
        })
        .collect()
}

#[test]
fn empty_picture_properties_work_in_body_and_header() {
    let picture =
        format!(r"{{\pict{{\*\picprop}}\pngblip\picwgoal720\pichgoal720{{\*\blipuid}} {PNG}}}");
    let source = format!(r"{{\rtf1{{\header H{picture}T\par}}A{picture}B}}");
    let output = convert(source.as_bytes(), FileFormat::Docx, &Options::new()).unwrap();
    let package = litchi_docx::Package::from_bytes(&output.output).unwrap();
    for part in ["/word/header1.xml", "/word/document.xml"] {
        let bytes = package.part_xml(part).unwrap().unwrap();
        let xml = std::str::from_utf8(&bytes).unwrap();
        assert_eq!(xml.matches("<w:drawing").count(), 1, "{xml}");
    }
    for target in targets() {
        assert!(warnings(&source, target).is_empty());
    }
}

fn embedded_png(output: Vec<u8>, target: FileFormat) -> Vec<u8> {
    match target {
        FileFormat::Docx => {
            let package = litchi_docx::Package::from_bytes(&output).unwrap();
            package
                .part_xml("/word/media/image1.png")
                .unwrap()
                .unwrap()
                .to_vec()
        },
        #[cfg(feature = "odt")]
        FileFormat::Odt => {
            let package = litchi_odf_common::core::OwnedPackage::from_bytes(output).unwrap();
            package.get_file("Pictures/Image1.png").unwrap().to_vec()
        },
        FileFormat::Doc => {
            let package = litchi_doc::Package::from_bytes(&output).unwrap();
            let doc = package.document();
            let runs = doc.paragraphs().unwrap()[0].runs().unwrap();
            let image = runs.iter().find_map(|r| r.image()).unwrap();
            doc.image_data(image).unwrap().data().unwrap().to_vec()
        },
        _ => unreachable!(),
    }
}

#[test]
fn the_visible_rectangle_uses_unscaled_goal_units() {
    use std::fmt::Write;
    let pixels = image::RgbaImage::from_fn(8, 8, |x, y| image::Rgba([x as u8, y as u8, 32, 255]));
    let mut bytes = std::io::Cursor::new(Vec::new());
    pixels
        .write_to(&mut bytes, image::ImageFormat::Png)
        .unwrap();
    let mut hex = String::new();
    for b in bytes.into_inner() {
        write!(hex, "{b:02x}").unwrap();
    }
    let source = format!(
        r"{{\rtf1 A{{\pict\pngblip\picwgoal800\pichgoal1600\picscalex150\picscaley50\piccropl200\piccropr100\piccropt-200\piccropb400 {hex}}}B}}"
    );
    for target in targets() {
        let out = convert(source.as_bytes(), target, &Options::new()).unwrap();
        if target == FileFormat::Docx {
            let pkg = litchi_docx::Package::from_bytes(&out.output).unwrap();
            let data = pkg.part_xml("/word/document.xml").unwrap().unwrap();
            let xml = std::str::from_utf8(&data).unwrap();
            assert!(xml.contains(r#"cx="476250" cy="444500""#), "{xml}");
        }
        let bytes = embedded_png(out.output, target);
        let image = image::load_from_memory(&bytes).unwrap().to_rgba8();
        assert_eq!(image.dimensions(), (5, 7));
        assert_eq!(image[(0, 0)][3], 0);
        assert_eq!(image[(0, 1)], pixels[(2, 0)]);
        assert_eq!(image[(4, 6)], pixels[(6, 5)]);
    }
}

#[test]
fn an_unrepresentable_crop_retains_the_image_and_warns() {
    let source =
        format!(r"{{\rtf1{{\pict\pngblip\picwgoal1\pichgoal20\piccropl-2147483647 {PNG}}}}}");
    for target in targets() {
        let out = convert(source.as_bytes(), target, &Options::new()).unwrap();
        assert!(warnings(&source, target).iter().any(|m| m.contains("crop")));
        assert_eq!(embedded_png(out.output, target).len(), PNG.len() / 2);
    }
}

#[test]
fn one_warning_per_omitted_context_including_paired_pictures() {
    let pic = format!(r"{{\pict\pngblip\picwgoal720\pichgoal720 {PNG}}}");
    let pair = format!(r"{{\*\shppict{pic}}}{{\nonshppict{pic}}}");
    let link = format!(
        r#"{{\field{{\*\fldinst HYPERLINK "https://example.org"}}{{\fldrslt {{\b {pair}}}}}}}"#
    );
    let include =
        format!(r#"{{\field{{\*\fldinst INCLUDEPICTURE "local.png"}}{{\fldrslt {pic}}}}}"#);
    let text = format!(r"{{\*\do\dptxbx{{\dptxbxtext before{pic}after}}}}");
    let source = format!(r"{{\rtf1 A{link}{include}{text}B{pic}}}");
    for target in targets() {
        let messages = warnings(&source, target);
        assert_eq!(messages.len(), 2, "{messages:?}");
        assert!(messages[0].contains("hyperlinks") && messages[0].contains("INCLUDEPICTURE"));
        assert!(messages[1].contains("text boxes"));
        let plain = format!(r"{{\rtf1 A{{\*\do\dptxbx{{\dptxbxtext plain}}}}{pair}B}}");
        assert!(warnings(&plain, target).is_empty());
    }
}

#[test]
fn a_legacy_copy_of_modern_shape_text_is_not_a_second_picture() {
    let pic = format!(r"{{\pict\pngblip\picwgoal720\pichgoal720 {PNG}}}");
    let modern = format!(
        r"{{\*\shpinst{{\sp{{\sn shapeType}}{{\sv 202}}}}{{\shptxt X{{\*\shppict{pic}}}Y}}}}"
    );
    let fallback = format!(
        r"{{\shprslt{{\*\do\dobxcolumn\dobypara\dodhgt0\dptxbx{{\dptxbxtext X{{\nonshppict{pic}}}Y}}\dpx1\dpy2\dpxsize2000\dpysize2000}}}}"
    );
    let source = format!(r"{{\rtf1 A{{\shp{modern}{fallback}}}B}}");
    let messages = warnings(&source, FileFormat::Docx);
    assert_eq!(messages.len(), 1, "{messages:?}");
    assert!(messages[0].contains("flattened"));
}

#[test]
fn the_writer_names_pictures_it_cannot_keep() {
    for target in targets() {
        for (kind, reason) in [("pngblip", "unrecognized"), ("macpict", "PICT")] {
            let source = format!(r"{{\rtf1 A{{\pict\{kind}\picwgoal720\pichgoal720 0102}}B}}");
            let messages = warnings(&source, target);
            assert!(
                messages.iter().any(|s| s.contains(reason)),
                "{target:?}: {messages:?}"
            );
        }
    }
    let input = r"{\rtf1 A{\pict\wmetafile8\picwgoal720\pichgoal720 0102}B}";
    assert!(
        warnings(input, FileFormat::Doc)
            .iter()
            .any(|s| s.contains("header"))
    );
}

#[test]
fn a_dropped_picture_does_not_hide_its_neighbour_or_repeat_its_loss() {
    use litchi_convert::{ImagePolicy, Severity};
    let source = format!(
        r"{{\rtf1 A{{\pict\macpict\picwgoal80\pichgoal80 0102}}{{\pict\pngblip\picwgoal80\pichgoal80 {PNG}}}B}}"
    );
    for target in targets() {
        let out = convert(
            source.as_bytes(),
            target,
            &Options::new().images(ImagePolicy::Drop),
        )
        .unwrap();
        let drops: Vec<_> = out
            .report
            .findings_in(Category::Images)
            .filter(|f| f.severity == Severity::Dropped)
            .collect();
        assert_eq!(drops.len(), 1, "{drops:?}");
        assert!(matches!(drops[0].reason, Reason::StoryPicture { .. }));
        assert_eq!(embedded_png(out.output, target).len(), PNG.len() / 2);
    }
}

#[test]
fn a_macintosh_picture_with_a_bitmap_fallback_needs_no_transcoding() {
    let pair = format!(
        r"{{\*\shppict{{\pict\macpict\picwgoal20\pichgoal20 0102}}}}{{\nonshppict{{\pict\pngblip\picwgoal80\pichgoal80 {PNG}}}}}"
    );
    let input = format!(r"{{\rtf1{{\header H{pair}T\par}}A{pair}B}}");
    let options = Options::new().images(litchi_convert::ImagePolicy::Drop);
    let out = convert(input.as_bytes(), FileFormat::Docx, &options).unwrap();
    let package = litchi_docx::Package::from_bytes(&out.output).unwrap();
    for part in ["/word/header1.xml", "/word/document.xml"] {
        let bytes = package.part_xml(part).unwrap().unwrap();
        let xml = std::str::from_utf8(&bytes).unwrap();
        assert_eq!(xml.matches("<w:drawing").count(), 1, "{xml}");
        assert!(xml.contains(r#"cx="50800""#), "{xml}");
    }
}

#[test]
fn a_cropped_photograph_stays_small_and_keeps_its_color_profile() {
    use image::ImageEncoder;
    use std::fmt::Write;
    let mut seed = 1u32;
    let pixels = image::RgbImage::from_fn(160, 120, |x, y| {
        seed = seed.wrapping_mul(1_664_525).wrapping_add(1_013_904_223);
        let noise = (seed >> 28) as u8;
        image::Rgb([x as u8 + noise, y as u8 + noise, 90 + noise])
    });
    let mut profile = vec![0; 128];
    profile[16..20].copy_from_slice(b"RGB ");
    let mut bytes = Vec::new();
    let mut encoder = image::codecs::jpeg::JpegEncoder::new_with_quality(&mut bytes, 80);
    encoder.set_icc_profile(profile.clone()).unwrap();
    encoder
        .write_image(&pixels, 160, 120, image::ExtendedColorType::Rgb8)
        .unwrap();
    let mut hex = String::new();
    for b in &bytes {
        write!(hex, "{b:02x}").unwrap();
    }
    let source =
        format!(r"{{\rtf1 A{{\pict\jpegblip\picwgoal1600\pichgoal1200\piccropl160 {hex}}}B}}");
    let out = convert(source.as_bytes(), FileFormat::Docx, &Options::new()).unwrap();
    let package = litchi_docx::Package::from_bytes(&out.output).unwrap();
    let names = ["/word/media/image1.jpeg", "/word/media/image1.jpg"];
    let data = names
        .iter()
        .find_map(|name| package.part_xml(name).ok().flatten())
        .unwrap();
    assert!(
        data.len() < bytes.len() * 2,
        "{} {}",
        data.len(),
        bytes.len()
    );
    let mut decoder = image::ImageReader::new(std::io::Cursor::new(&data[..]))
        .with_guessed_format()
        .unwrap()
        .into_decoder()
        .unwrap();
    use image::ImageDecoder;
    assert_eq!(decoder.dimensions(), (144, 120));
    assert_eq!(decoder.icc_profile().unwrap(), Some(profile));
}
