//! A tracked deletion must not turn into an active field during conversion.
#![cfg(all(feature = "rtf", feature = "odt"))]
use litchi_convert::{Category, FileFormat, Options, convert};

#[test]
fn a_deleted_date_and_footer_page_cannot_be_recalculated() {
    let s=br"{\rtf1{\footer A{\field{\*\fldinst {\deleted PAGE}}{\fldrslt {\deleted 77}}}B}C{\field{\*\fldinst {\deleted DATE}}{\fldrslt {\deleted 1999}}}D}";
    let out = convert(s, FileFormat::Docx, &Options::new()).unwrap();
    let doc = litchi_docx::Package::from_bytes(&out.output).unwrap();
    for part in ["/word/document.xml", "/word/footer1.xml"] {
        let bytes = doc.part_xml(part).unwrap().unwrap();
        let xml = std::str::from_utf8(&bytes).unwrap();
        assert!(
            !xml.contains("fldChar") && !xml.contains("instrText"),
            "{part}"
        );
    }
}
