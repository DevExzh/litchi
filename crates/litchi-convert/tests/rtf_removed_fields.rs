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
fn a_header_form_field_stays_out_of_the_body() {
    let s = br"{\rtf1{\header H {\field{\*\fldinst FORMTEXT {\*\formfield{\fftype0{\*\ffname A}}}}{\fldrslt old}} h}Body}";
    let out = convert(s, FileFormat::Docx, &Options::new()).unwrap();
    assert!(out.report.findings_in(Category::Controls).next().is_some());
    let doc = litchi_docx::Package::from_bytes(&out.output).unwrap();
    let bytes = doc.part_xml("/word/document.xml").unwrap().unwrap();
    let xml = std::str::from_utf8(&bytes).unwrap();
    assert!(xml.contains("Body") && !xml.contains("fldChar"), "{xml}");
}

#[test]
fn a_deleted_cell_mark_is_a_revision_on_the_paragraph_end() {
    let input = br"{\rtf1\ansi\trowd\cellx2400\pard\intbl A{\deleted Old\par}B\cell\row}";
    let out = convert(input, FileFormat::Docx, &Options::new()).unwrap();
    let doc = litchi_docx::Package::from_bytes(&out.output).unwrap();
    let bytes = doc.part_xml("/word/document.xml").unwrap().unwrap();
    let xml = std::str::from_utf8(&bytes).unwrap();
    let cell = xml
        .split_once("<w:tc>")
        .unwrap()
        .1
        .split_once("</w:tc>")
        .unwrap()
        .0;
    let (first, second) = cell.split_once("</w:p>").unwrap();
    assert!(first.contains("<w:delText>Old</w:delText>"), "{cell}");
    assert!(
        first.split_once("</w:pPr>").unwrap().0.contains("<w:del "),
        "{cell}"
    );
    assert!(second.contains(">B<"), "{cell}");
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

#[test]
fn retained_insertions_without_history_are_reported() {
    for s in [
        r"{\header {\revised Header}}",
        r"{\footnote {\revised Note}}",
        r"{\field{\*\fldinst PAGE}{\fldrslt {\revised 1}}}",
    ] {
        let input = format!(r"{{\rtf1\ansi A{s}B}}");
        let out = convert(input.as_bytes(), FileFormat::Docx, &Options::new()).unwrap();
        assert!(
            out.report
                .findings_in(Category::TrackedChanges)
                .any(|f| format!("{:?}", f.reason).contains("insertion")),
            "{s}"
        );
    }
}

#[test]
fn a_deleted_link_keeps_each_cached_runs_reviewer_without_a_live_address() {
    let s = br#"{\rtf1\ansi{\*\revtbl{First;}{Ada;}}A{\field{\*\fldinst {\deleted HYPERLINK "https://example.org/Old"}}{\fldrslt {\deleted\revauthdel1\revdttmdel132500111 Removed}{\deleted\revauthdel0 Other}}}B}"#;
    let out = convert(s, FileFormat::Docx, &Options::new()).unwrap();
    let doc = litchi_docx::Package::from_bytes(&out.output).unwrap();
    let bytes = doc.part_xml("/word/document.xml").unwrap().unwrap();
    let xml = std::str::from_utf8(&bytes).unwrap();
    assert!(doc.document().unwrap().hyperlinks().unwrap().is_empty());
    assert!(!xml.contains("example.org") && !xml.contains("instrText"));
    let (first, second) = xml.split_once("</w:del>").unwrap();
    assert!(first.contains(">Removed<") && first.contains("w:author=\"Ada\""));
    assert!(first.contains("w:date=\"2026-05-25T10:15:00Z\""));
    assert!(second.contains(">Other<") && second.contains("w:author=\"First\""));
}
