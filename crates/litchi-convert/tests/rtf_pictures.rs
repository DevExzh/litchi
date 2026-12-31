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
