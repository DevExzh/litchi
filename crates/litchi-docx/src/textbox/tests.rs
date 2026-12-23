use super::*;
use litchi_opc::OpcPackage;
use litchi_opc::PackURI;

const TEXT_BOX_FIXTURE: &[u8] = include_bytes!(
    "../../../../test-data/libreoffice-core/sw/qa/core/objectpositioning/data/do-not-capture-draw-objs-on-page-draw-wrap-none.docx"
);

/// Wrap a body fragment in a `w:document` root for the given dialect.
fn document(strict: bool, body: &str) -> String {
    let (w, a, wp) = if strict {
        (
            "http://purl.oclc.org/ooxml/wordprocessingml/main",
            "http://purl.oclc.org/ooxml/drawingml/main",
            "http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing",
        )
    } else {
        (
            "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
            "http://schemas.openxmlformats.org/drawingml/2006/main",
            "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
        )
    };
    format!(
        "<w:document xmlns:w=\"{w}\" xmlns:a=\"{a}\" xmlns:wp=\"{wp}\" \
         xmlns:wps=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\" \
         xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\" \
         xmlns:v=\"urn:schemas-microsoft-com:vml\"><w:body>{body}</w:body></w:document>"
    )
}

/// A floating DrawingML text box with explicit body properties.
fn floating_text_box() -> String {
    "<w:p><w:r><w:drawing><wp:anchor>\
     <wp:extent cx=\"1828800\" cy=\"914_400\"/><wp:docPr id=\"7\" name=\"Box 7\"/>\
     <a:graphic><a:graphicData uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\">\
     <wps:wsp><wps:cNvSpPr id=\"7\" name=\"Box 7\"/>\
     <wps:spPr><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></wps:spPr>\
     <wps:txbx><w:txbxContent><w:p><w:r><w:t>Hello</w:t></w:r></w:p></w:txbxContent></wps:txbx>\
     <wps:bodyPr lIns=\"182880\" tIns=\"91440\" rIns=\"182880\" bIns=\"91440\" anchor=\"ctr\" \
     anchorCtr=\"1\" vert=\"vert270\" wrap=\"none\" numCol=\"2\" spcFirstLastPara=\"1\">\
     <a:spAutoFit/></wps:bodyPr>\
     </wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>"
        .to_string()
}

#[test]
fn parses_floating_text_box_body_properties() {
    let xml = document(false, &floating_text_box());
    let text_boxes = load_text_boxes(xml.as_bytes()).unwrap();
    assert_eq!(text_boxes.len(), 1);
    let text_box = &text_boxes[0];
    assert_eq!(text_box.id, Some(7));
    assert_eq!(text_box.name.as_deref(), Some("Box 7"));
    assert_eq!(text_box.anchor, TextBoxAnchor::Floating);
    assert_eq!(text_box.preset, Some(Preset::Rect));
    assert!(!text_box.is_word_art());
    assert_eq!(text_box.text(), "Hello");
    let body = &text_box.body;
    assert_eq!(
        body.insets,
        TextBoxInsets {
            left: Coordinate32::from(182880),
            top: Coordinate32::from(91440),
            right: Coordinate32::from(182880),
            bottom: Coordinate32::from(91440),
        }
    );
    assert_eq!(body.vertical_anchor, TextVerticalAnchor::Center);
    assert!(body.anchor_center);
    assert_eq!(body.direction, TextDirection::Vertical270);
    assert_eq!(body.wrap, TextWrap::None);
    assert_eq!(body.autofit, TextBoxAutofit::Shape);
    assert_eq!(body.column_count.get(), 2);
    assert!(body.space_first_last_paragraph);
}

#[test]
fn parses_multi_paragraph_story_with_run_formatting() {
    let body = "<w:p><w:r><w:drawing><wp:inline><wp:docPr id=\"1\" name=\"InlineBox\"/>\
         <a:graphic><a:graphicData uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\">\
         <wps:wsp><wps:txbx><w:txbxContent>\
         <w:p><w:r><w:t>First</w:t></w:r></w:p>\
         <w:p>\
         <w:r><w:rPr><w:b/></w:rPr><w:t>Bold</w:t></w:r>\
         <w:r><w:rPr><w:i w:val=\"0\"/><w:u w:val=\"single\"/></w:rPr><w:t>plain</w:t></w:r>\
         <w:r><w:t>a</w:t><w:tab/><w:t>b</w:t><w:br/><w:t>c</w:t></w:r>\
         </w:p>\
         </w:txbxContent></wps:txbx><wps:bodyPr><a:noAutofit/></wps:bodyPr></wps:wsp>\
         </a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>";
    let xml = document(false, body);
    let text_boxes = load_text_boxes(xml.as_bytes()).unwrap();
    assert_eq!(text_boxes.len(), 1);
    let text_box = &text_boxes[0];
    assert_eq!(text_box.anchor, TextBoxAnchor::Inline);
    assert_eq!(text_box.paragraphs.len(), 2);
    assert_eq!(text_box.text(), "First\nBoldplaina\tb\nc");
    let runs = &text_box.paragraphs[1].runs;
    assert_eq!(runs[0].bold, Some(true));
    assert_eq!(runs[1].italic, Some(false));
    assert_eq!(runs[1].underline, Some(TextUnderline::Single));
    assert_eq!(text_box.body.autofit, TextBoxAutofit::None);
    // Undeclared body properties fall back to the ECMA-376 defaults.
    assert_eq!(text_box.body.column_count, Columns::ONE);
    assert_eq!(
        text_box.body.insets.left.as_emu(),
        Some(DEFAULT_HORIZONTAL_INSET_EMU)
    );
    assert_eq!(
        text_box.body.insets.top.as_emu(),
        Some(DEFAULT_VERTICAL_INSET_EMU)
    );
}

#[test]
fn parses_word_art_warp_and_styling_flags() {
    let body = "<w:p><w:r><w:drawing><wp:anchor><wp:docPr id=\"9\" name=\"WordArt 1\"/>\
         <a:graphic><a:graphicData uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\">\
         <wps:wsp>\
         <wps:spPr><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></wps:spPr>\
         <wps:txbx><w:txbxContent><w:p>\
         <w:r><w:rPr><w14:textFill><w14:solidFill><w14:srgbClr w14:val=\"FF0000\"/></w14:solidFill></w14:textFill></w:rPr>\
         <w:t>Warped</w:t></w:r>\
         </w:p></w:txbxContent></wps:txbx>\
         <wps:bodyPr fromWordArt=\"1\"><a:prstTxWarp prst=\"textArchUp\"><a:avLst/></a:prstTxWarp><a:noAutofit/></wps:bodyPr>\
         </wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>";
    let xml = document(false, body);
    let text_boxes = load_text_boxes(xml.as_bytes()).unwrap();
    assert_eq!(text_boxes.len(), 1);
    let text_box = &text_boxes[0];
    assert!(text_box.is_word_art());
    let word_art = text_box.word_art.unwrap();
    assert_eq!(word_art.warp, Some(TextPreset::ArchUp));
    assert!(word_art.has_text_fill);
    assert!(!word_art.has_text_outline);
    assert!(!word_art.has_text_effects);
    assert_eq!(text_box.text(), "Warped");
}

#[test]
fn preset_attributes_apply_xml_schema_token_whitespace() {
    let body = "<w:p><w:r><w:drawing><wp:inline><wps:wsp>\
         <wps:spPr><a:prstGeom prst=\" &#x9;rect&#xA;&#xD; \"/></wps:spPr>\
         <wps:bodyPr fromWordArt=\"1\">\
         <a:prstTxWarp prst=\"&#xD; textArchUp &#x9;\"/>\
         </wps:bodyPr></wps:wsp></wp:inline></w:drawing></w:r></w:p>";
    let xml = document(false, body);
    let text_boxes = load_text_boxes(xml.as_bytes()).unwrap();
    assert_eq!(text_boxes.len(), 1);
    assert_eq!(text_boxes[0].preset, Some(Preset::Rect));
    assert_eq!(
        text_boxes[0]
            .word_art
            .as_ref()
            .and_then(|word_art| word_art.warp),
        Some(TextPreset::ArchUp)
    );
}

#[test]
fn text_no_shape_warp_is_not_word_art() {
    let body = "<w:p><w:r><w:drawing><wp:anchor><wp:docPr id=\"2\" name=\"Plain\"/>\
         <a:graphic><a:graphicData uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\">\
         <wps:wsp><wps:txbx><w:txbxContent><w:p><w:r><w:t>x</w:t></w:r></w:p></w:txbxContent></wps:txbx>\
         <wps:bodyPr><a:prstTxWarp prst=\"textNoShape\"><a:avLst/></a:prstTxWarp></wps:bodyPr>\
         </wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>";
    let xml = document(false, body);
    let text_boxes = load_text_boxes(xml.as_bytes()).unwrap();
    assert_eq!(text_boxes.len(), 1);
    assert!(!text_boxes[0].is_word_art());
}

#[test]
fn rejects_tokens_outside_closed_geometry_domains() {
    let shape = "<w:p><w:r><w:drawing><wp:inline><wps:wsp><wps:spPr>\
         <a:prstGeom prst=\"customShape\"/>\
         </wps:spPr></wps:wsp></wp:inline></w:drawing></w:r></w:p>";
    let error = load_text_boxes(document(false, shape).as_bytes()).unwrap_err();
    assert!(error.to_string().contains("customShape"));

    let warp = "<w:p><w:r><w:drawing><wp:inline><wps:wsp><wps:bodyPr>\
         <a:prstTxWarp prst=\"textButtonUp\"/>\
         </wps:bodyPr></wps:wsp></wp:inline></w:drawing></w:r></w:p>";
    let error = load_text_boxes(document(false, warp).as_bytes()).unwrap_err();
    assert!(error.to_string().contains("textButtonUp"));

    let missing_shape = "<w:p><w:r><w:drawing><wp:inline><wps:wsp><wps:spPr>\
         <a:prstGeom/>\
         </wps:spPr></wps:wsp></wp:inline></w:drawing></w:r></w:p>";
    let error = load_text_boxes(document(false, missing_shape).as_bytes()).unwrap_err();
    assert!(error.to_string().contains("missing required prst"));

    let missing_warp = "<w:p><w:r><w:drawing><wp:inline><wps:wsp><wps:bodyPr>\
         <a:prstTxWarp/>\
         </wps:bodyPr></wps:wsp></wp:inline></w:drawing></w:r></w:p>";
    let error = load_text_boxes(document(false, missing_warp).as_bytes()).unwrap_err();
    assert!(error.to_string().contains("missing required prst"));
}

#[test]
fn rejects_invalid_body_and_run_domains() {
    for attribute in [
        "anchor=\"middle\"",
        "vert=\"diagonal\"",
        "wrap=\"tight\"",
        "anchorCtr=\"on\"",
        "numCol=\"17\"",
        "lIns=\"2147483648\"",
    ] {
        let shape = format!(
            "<w:p><w:r><w:drawing><wp:inline><wps:wsp><wps:bodyPr {attribute}/></wps:wsp>\
             </wp:inline></w:drawing></w:r></w:p>"
        );
        assert!(
            load_text_boxes(document(false, &shape).as_bytes()).is_err(),
            "accepted {attribute}"
        );
    }

    let run = "<w:p><w:r><w:drawing><wp:inline><wps:wsp><wps:txbx><w:txbxContent>\
         <w:p><w:r><w:rPr><w:u w:val=\"vendor\"/></w:rPr><w:t>x</w:t></w:r></w:p>\
         </w:txbxContent></wps:txbx></wps:wsp></wp:inline></w:drawing></w:r></w:p>";
    assert!(load_text_boxes(document(false, run).as_bytes()).is_err());
}

#[test]
fn parses_vml_text_box_fallback() {
    let body = "<w:p><w:r><w:pict>\
         <v:shape id=\"Text Box 3\" style=\"position:absolute;width:100pt;height:50pt\">\
         <v:textbox><w:txbxContent>\
         <w:p><w:r><w:t>Legacy</w:t></w:r></w:p>\
         </w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>";
    let xml = document(false, body);
    let text_boxes = load_text_boxes(xml.as_bytes()).unwrap();
    assert_eq!(text_boxes.len(), 1);
    let text_box = &text_boxes[0];
    assert_eq!(text_box.anchor, TextBoxAnchor::Vml);
    assert_eq!(text_box.name.as_deref(), Some("Text Box 3"));
    assert_eq!(text_box.text(), "Legacy");
    assert!(!text_box.is_word_art());
    // VML has no bodyPr; the typed defaults apply.
    assert_eq!(text_box.body, TextBoxBodyProperties::default());
}

#[test]
fn parses_vml_textpath_word_art() {
    let body = "<w:p><w:r><w:pict>\
         <v:shape id=\"WordArt 4\" style=\"width:100pt;height:50pt\">\
         <v:textpath on=\"1\" string=\"Curved\"/>\
         <v:textbox><w:txbxContent><w:p><w:r><w:t>Curved</w:t></w:r></w:p></w:txbxContent></v:textbox>\
         </v:shape></w:pict></w:r></w:p>";
    let xml = document(false, body);
    let text_boxes = load_text_boxes(xml.as_bytes()).unwrap();
    assert_eq!(text_boxes.len(), 1);
    let text_box = &text_boxes[0];
    assert_eq!(text_box.anchor, TextBoxAnchor::Vml);
    assert!(text_box.is_word_art());
    assert_eq!(text_box.word_art.unwrap().warp, None);
    assert_eq!(text_box.text(), "Curved");
}

#[test]
fn parses_strict_namespace_text_box() {
    let xml = document(true, &floating_text_box());
    let text_boxes = load_text_boxes(xml.as_bytes()).unwrap();
    assert_eq!(text_boxes.len(), 1);
    let text_box = &text_boxes[0];
    assert_eq!(text_box.id, Some(7));
    assert_eq!(text_box.anchor, TextBoxAnchor::Floating);
    assert_eq!(text_box.body.autofit, TextBoxAutofit::Shape);
    assert_eq!(text_box.text(), "Hello");
}

#[test]
fn rejects_malformed_and_oversized_input() {
    // Unterminated document XML.
    let xml = document(false, &floating_text_box());
    let truncated = &xml.as_bytes()[..xml.len() / 2];
    assert!(load_text_boxes(truncated).is_err());

    // Oversized document XML is rejected before parsing.
    let oversized = vec![b' '; MAX_DOCUMENT_XML + 1];
    assert!(load_text_boxes(&oversized).is_err());

    // DTDs are rejected.
    let dtd = "<!DOCTYPE w:document [<!ENTITY x \"y\">]><w:document \
               xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body/></w:document>";
    assert!(load_text_boxes(dtd.as_bytes()).is_err());
}

#[test]
fn ignores_drawings_without_text_stories() {
    let body = "<w:p><w:r><w:drawing><wp:inline><wp:docPr id=\"5\" name=\"Picture\"/>\
         <a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/picture\">\
         </a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>";
    let xml = document(false, body);
    assert!(load_text_boxes(xml.as_bytes()).unwrap().is_empty());
}

#[test]
fn empty_shape_bodies_do_not_consume_text_box_slots() {
    let empty = "<w:p><w:r><w:drawing><wp:anchor><wps:wsp><wps:bodyPr/></wps:wsp></wp:anchor></w:drawing></w:r></w:p>";
    let mut body = empty.repeat(300);
    body.push_str(&floating_text_box());
    body.push_str(&empty.replace("<wps:bodyPr/>", r#"<wps:cNvSpPr txBox="1"/><wps:bodyPr/>"#));
    let boxes = load_text_boxes(document(false, &body).as_bytes()).unwrap();
    assert_eq!(boxes.len(), 2);
    assert_eq!(boxes[0].text(), "Hello");
    assert_eq!(boxes[1].text(), "");
    let excess = floating_text_box().repeat(MAX_TEXT_BOXES + 1);
    assert!(load_text_boxes(document(false, &excess).as_bytes()).is_err());
}

#[test]
fn reads_libreoffice_text_box_fixture() {
    let package =
        OpcPackage::from_bytes(TEXT_BOX_FIXTURE, litchi_opc::SourceLimits::default()).unwrap();
    let document = package
        .get_part(&PackURI::new("/word/document.xml").unwrap())
        .unwrap();
    let text_boxes = load_text_boxes(document.blob()).unwrap();
    // The `mc:Choice Requires=\"wps\"` form is collapsed to its VML
    // fallback, so the shape surfaces as a VML-anchored text box.
    let text_box = text_boxes
        .iter()
        .find(|text_box| text_box.name.as_deref() == Some("Rectangle 6"))
        .expect("fixture carries a VML fallback text box");
    assert_eq!(text_box.anchor, TextBoxAnchor::Vml);
    assert_eq!(text_box.text(), "<Text>");
}
