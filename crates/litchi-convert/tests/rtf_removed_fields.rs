//! A tracked deletion must not turn into an active field during conversion.
#![cfg(all(feature = "rtf", feature = "odt"))]
use litchi_convert::{Category, FileFormat, Options, convert};

#[test]
fn omitted_notes_are_named_in_every_target() {
    let s = br"{\rtf1 A{\deleted{\super\chftn}{\footnote\chftn Removed}}B}";
    for target in [FileFormat::Docx, FileFormat::Odt, FileFormat::Doc] {
        let out = convert(s, target, &Options::new()).unwrap();
        assert!(
            out.report
                .findings_in(Category::TrackedChanges)
                .any(|f| format!("{:?}", f.reason).contains("note")),
            "{target:?}"
        );
    }
}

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

#[test]
fn word_shape_field_keeps_only_current_text_and_warns_for_flattening() {
    let input=br"{\rtf1 A{\field{\*\fldinst SHAPE}{\fldrslt{\shp{\*\shpinst{\sp{\sn shapeType}{\sv 202}}{\shptxt Left{\deleted Old}Right\par}}}}}}B}";
    let out = convert(input, FileFormat::Docx, &Options::new()).unwrap();
    let doc = litchi_docx::Package::from_bytes(&out.output).unwrap();
    let bytes = doc.part_xml("/word/document.xml").unwrap().unwrap();
    let xml = std::str::from_utf8(&bytes).unwrap();
    assert!(xml.contains("LeftRight") && !xml.contains("Old"), "{xml}");
    assert!(out.report.findings_in(Category::Shapes).next().is_some());
}
