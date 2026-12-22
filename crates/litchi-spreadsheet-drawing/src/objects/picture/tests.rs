use super::{Limits, PictureFormat, Relationships, format_picture, rt};
use crate::objects::EMPTY_DRAWING;

#[test]
fn click_precedes_extensions_in_an_explicitly_empty_identity() {
    let xml = EMPTY_DRAWING.replace(
        "</xdr:wsDr>",
        concat!(
            "<xdr:oneCellAnchor><xdr:pic><xdr:nvPicPr><xdr:cNvPr id='1' name='a'></xdr:cNvPr>",
            "</xdr:nvPicPr><xdr:blipFill><a:blip/><a:srcRect/></xdr:blipFill>",
            "</xdr:pic></xdr:oneCellAnchor></xdr:wsDr>"
        ),
    );
    let change = PictureFormat {
        crop: [Some(500), None, None, None],
        decorative: Some(true),
        hyperlink: Some(Some("https://example.org".into())),
        ..Default::default()
    };
    let (bytes, _) = format_picture(
        xml.as_bytes(),
        &Relationships::new("/xl/drawings".into()),
        0,
        &change,
        &Limits::DEFAULT,
    )
    .unwrap()
    .unwrap();
    let result = String::from_utf8(bytes).unwrap();
    assert!(result.contains("<a:srcRect l=\"500\"/>"));
    assert!(result.find("<a:hlinkClick").unwrap() < result.find("<a:extLst").unwrap());
}

#[test]
fn strict_picture_keeps_other_attributes_and_shared_references() {
    let xml = concat!(
        "\u{feff}<wsDr xmlns='http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing' ",
        "xmlns:d='http://purl.oclc.org/ooxml/drawingml/main' ",
        "xmlns:q='http://purl.oclc.org/ooxml/officeDocument/relationships'>",
        "<oneCellAnchor><pic><nvPicPr><cNvPr id='1' name='test'>",
        "<d:hlinkClick q:id='u&#114;l'> </d:hlinkClick><d:extLst><d:ext uri='other'>",
        "<x:keep xmlns:x='urn:test' xmlns:q='http://purl.oclc.org/ooxml/officeDocument/relatio&#110;ships' q:id='u&#114;l'/></d:ext></d:extLst>",
        "</cNvPr></nvPicPr><blipFill><d:blip q:embed='image'>",
        "<d:alphaModFix amt='70.00%'/></d:blip><!--keep-->",
        "<d:srcRect l = '3.500%' t='1%'/></blipFill></pic></oneCellAnchor></wsDr>"
    );
    let mut rels = Relationships::new("/xl/drawings".into());
    rels.add_relationship(
        rt::STRICT_HYPERLINK.into(),
        "https://example.org".into(),
        "url".into(),
        true,
    );
    let change = PictureFormat {
        crop: [Some(3500), Some(2500), None, None],
        opacity: Some(70_000),
        hyperlink: Some(None),
        ..Default::default()
    };
    for shared in [true, false] {
        let source = if shared {
            xml.to_owned()
        } else {
            xml.replace(" q:id='u&#114;l'/>", "/>")
        };
        let (result, links) =
            format_picture(source.as_bytes(), &rels, 0, &change, &Limits::DEFAULT)
                .unwrap()
                .unwrap();
        assert_eq!(links.unwrap().get("url").is_some(), shared);
        let expected = source
            .replace("<d:hlinkClick q:id='u&#114;l'> </d:hlinkClick>", "")
            .replace("t='1%'", "t='2.5%'");
        assert_eq!(result, expected.as_bytes());
    }
}
