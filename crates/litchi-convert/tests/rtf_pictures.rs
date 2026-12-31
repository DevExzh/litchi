//! Word stores two renditions of a single inline picture.
#![cfg(feature = "rtf")]

use litchi_convert::{FileFormat, Options, convert};

const PNG: &str = "89504e470d0a1a0a0000000d4948445200000001000000010802000000907753de0000000c49444154789c63606060000000040001f61738550000000049454e44ae426082";

#[test]
fn one_picture_per_pair_in_source_order() {
    for first in [PNG, "00", "89504e470d0a1a0a"] {
        let gap = if first == "00" { "\r\n" } else { "" };
        let source = format!(
            r"{{\rtf1 A{{\*\shppict{{\pict\pngblip\picwgoal100 {first}}}}}{gap}{{\nonshppict{{\pict\pngblip\picwgoal200 {PNG}}}}}B}}"
        );
        let out = convert(source.as_bytes(), FileFormat::Docx, &Options::new()).unwrap();
        let pkg = litchi_docx::Package::from_bytes(&out.output).unwrap();
        let xml = pkg.part_xml("/word/document.xml").unwrap().unwrap();
        let xml = std::str::from_utf8(&xml).unwrap();
        assert_eq!(xml.matches("<w:drawing").count(), 1, "{xml}");
        let width = if first == PNG { 100 } else { 200 };
        assert!(xml.contains(&format!("cx=\"{}\"", width * 635)), "{xml}");
        let out = convert(source.as_bytes(), FileFormat::Doc, &Options::new()).unwrap();
        let pkg = litchi_doc::Package::from_bytes(&out.output).unwrap();
        let paras = pkg.document().paragraphs().unwrap();
        assert_eq!(paras[0].text().unwrap(), "A\u{1}B");
    }
}

#[test]
fn doc_displays_mac_pictures_as_png_and_reports_the_conversion() {
    use litchi_convert::{ImageKind, Reason};
    use std::fmt::Write;

    let mut source = String::from(r"{\rtf1 A{\pict\macpict\picwgoal1440\pichgoal720 ");
    for byte in
        include_bytes!("../../../test-data/metafiles/pict/govdocs1-002680-doc-b2e139a62a.pict")
    {
        write!(source, "{byte:02x}").unwrap();
    }
    source.push_str("}B}");
    let out = convert(source.as_bytes(), FileFormat::Doc, &Options::new()).unwrap();
    assert!(out.report.findings().iter().any(|f| matches!(
        f.reason,
        Reason::Transcoded {
            from: ImageKind::Pict,
            to: ImageKind::Png
        }
    )));
    let doc = litchi_doc::Package::from_bytes(&out.output)
        .unwrap()
        .document();
    let p = &doc.paragraphs().unwrap()[0];
    assert_eq!(p.text().unwrap(), "A\u{1}B");
    let runs = p.runs().unwrap();
    let image = doc.image_data(runs[1].image().unwrap()).unwrap();
    assert!(image.data().unwrap().starts_with(b"\x89PNG"));
}
