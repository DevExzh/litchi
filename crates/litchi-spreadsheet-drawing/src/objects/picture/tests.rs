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

#[test]
fn repairing_broken_links_and_crop_preserves_unrelated_markup() {
    let rels = Relationships::new("/xl/drawings".into());
    let drawing = |link: &str| {
        let picture = format!(
            "<xdr:twoCellAnchor><xdr:pic><xdr:nvPicPr><xdr:cNvPr id='7'>{link}</xdr:cNvPr>\
             </xdr:nvPicPr><xdr:blipFill><a:blip/><a:srcRect l='abc' t='12' other='keep'/>\
             </xdr:blipFill></xdr:pic></xdr:twoCellAnchor></xdr:wsDr>"
        );
        EMPTY_DRAWING.replace("</xdr:wsDr>", &picture)
    };
    let mut change = PictureFormat {
        hyperlink: Some(None),
        ..Default::default()
    };
    for id in ["", "absent"] {
        let src = drawing(&format!(
            "<a:hlinkClick xmlns:r='{}' r:id='{id}'/>",
            super::super::RELATIONSHIP_NS
        ));
        let (bytes, _) = format_picture(src.as_bytes(), &rels, 0, &change, &Limits::DEFAULT)
            .unwrap()
            .unwrap();
        assert_eq!(bytes, drawing("").as_bytes());
    }
    let src = drawing("<a:hlinkClick><a:snd/></a:hlinkClick>");
    let err = format_picture(src.as_bytes(), &rels, 0, &change, &Limits::DEFAULT).unwrap_err();
    assert!(err.to_string().contains("child content"));
    let src = drawing("");
    change.crop[1] = Some(1000);
    assert!(format_picture(src.as_bytes(), &rels, 0, &change, &Limits::DEFAULT).is_err());
    change.crop = [Some(1000); 4];
    let (bytes, _) = format_picture(src.as_bytes(), &rels, 0, &change, &Limits::DEFAULT)
        .unwrap()
        .unwrap();
    let output = String::from_utf8(bytes).unwrap();
    assert!(output.contains("l='1000' t='1000' other='keep'"));
    assert!(
        format_picture(output.as_bytes(), &rels, 0, &change, &Limits::DEFAULT)
            .unwrap()
            .is_none()
    );
}

#[test]
fn selection_skips_groups_and_counts_references_before_the_selected_picture() {
    let picture = "<xdr:pic><xdr:nvPicPr><xdr:cNvPr id='4'/></xdr:nvPicPr><xdr:blipFill><a:blip/></xdr:blipFill></xdr:pic>";
    let click = format!(
        "<a:hlinkClick xmlns:r='{}' r:id='link'/>",
        super::super::RELATIONSHIP_NS
    );
    let linked = picture.replace("id='4'/>", &format!("id='5'>{click}</xdr:cNvPr>"));
    let source = EMPTY_DRAWING.replace(
        "</xdr:wsDr>",
        &format!(
            "<xdr:oneCellAnchor><xdr:grpSp>{linked}</xdr:grpSp></xdr:oneCellAnchor>\
         <xdr:oneCellAnchor><xdr:from/>{picture}</xdr:oneCellAnchor>\
         <xdr:absoluteAnchor><xdr:pos/><xdr:ext/>{linked}</xdr:absoluteAnchor></xdr:wsDr>"
        ),
    );
    let mut rels = Relationships::new("/xl/drawings".into());
    rels.add_relationship(
        rt::HYPERLINK.into(),
        "#Home!A1".into(),
        "link".into(),
        false,
    );
    let change = PictureFormat {
        hyperlink: Some(None),
        ..Default::default()
    };
    let (xml, links) = format_picture(source.as_bytes(), &rels, 1, &change, &Limits::DEFAULT)
        .unwrap()
        .unwrap();
    let at = source.rfind(&click).unwrap();
    let mut expected = source.clone();
    expected.replace_range(at..at + click.len(), "");
    assert_eq!(xml, expected.as_bytes());
    assert!(links.unwrap().get("link").is_some());
    let limit = Limits {
        max_elements: 2,
        ..Limits::DEFAULT
    };
    assert!(format_picture(source.as_bytes(), &rels, 0, &change, &limit).is_err());
}
