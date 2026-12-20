//! Focused semantic and bounded-scanner coverage for action settings.

use super::codec;
use super::model::{Jump, Kind, Trigger};
use super::package::Limits;

#[test]
fn classifies_reserved_powerpoint_action_values() {
    assert_eq!(
        super::model::classify(Some("ppaction://hlinkshowjump?jump=nextslide"), false),
        Kind::SlideShowJump(Jump::NextSlide)
    );
    assert_eq!(
        super::model::classify(Some("ppaction://customshow?id=42"), false),
        Kind::CustomShow { id: 42 }
    );
    assert_eq!(
        super::model::classify(Some("ppaction://hlinkpres?slideindex=7"), true),
        Kind::Presentation {
            start_slide_index: 7
        }
    );
    assert_eq!(
        super::model::classify(Some("ppaction://macro?name=Module1.Run"), false),
        Kind::Macro
    );
    assert_eq!(
        super::model::classify(Some("urn:vendor:custom"), false),
        Kind::Unknown
    );
    assert_eq!(super::model::classify(None, true), Kind::Hyperlink);
    assert_eq!(super::model::classify(None, false), Kind::None);
}

#[test]
fn scans_strict_click_and_hover_namespaces() {
    let xml = br#"<p:sld xmlns:p="http://purl.oclc.org/ooxml/presentationml/main" xmlns:a="http://purl.oclc.org/ooxml/drawingml/main" xmlns:r="http://purl.oclc.org/ooxml/officeDocument/relationships"><a:hlinkClick r:id="rId1"/><a:hlinkHover action="ppaction://program"/></p:sld>"#;
    let actions = codec::scan(xml, &mut Limits::default()).expect("strict action scan");
    assert_eq!(actions.len(), 2);
    assert_eq!(actions[0].trigger, Trigger::Click);
    assert_eq!(actions[0].relationship_id.as_deref(), Some("rId1"));
    assert_eq!(actions[1].trigger, Trigger::Hover);
}

#[test]
fn reads_only_action_attributes_in_their_own_namespace() {
    let xml = br#"<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
        xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
        xmlns:q="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        xmlns:x="urn:vendor"><a:hlinkClick x:history="1" endSnd=" true " x:action="foreign"
        tooltip="A &amp; B" q:id="rId2" tgtFrame="_blank" highlightClick="&#49;"
        id="other" action="ppaction://program" history="0" x:tooltip="foreign"/></p:sld>"#;
    let actions = codec::scan(xml, &mut Limits::default()).unwrap();
    let click = &actions[0];
    assert_eq!(click.relationship_id.as_deref(), Some("rId2"));
    assert_eq!(click.action.as_deref(), Some("ppaction://program"));
    assert_eq!(click.tooltip.as_deref(), Some("A & B"));
    assert_eq!(click.target_frame.as_deref(), Some("_blank"));
    assert!(click.highlight_click);
    assert!(!click.history);
    assert!(click.end_sound);
}

#[test]
fn rejects_duplicate_relationship_attributes() {
    let xml = br#"<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><a:hlinkClick r:id="one" r:id="two"/></p:sld>"#;
    assert!(codec::scan(xml, &mut Limits::default()).is_err());
}

#[test]
fn rejects_relationship_id_aliases_even_when_the_first_is_empty() {
    let xml = br#"<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
        xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
        xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        xmlns:q="http://purl.oclc.org/ooxml/officeDocument/relationships">
        <a:hlinkClick r:id="" q:id="rId2"/></p:sld>"#;
    assert!(codec::scan(xml, &mut Limits::default()).is_err());
}

#[test]
fn rejects_non_slide_roots() {
    let xml = br#"<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>"#;
    assert!(codec::scan(xml, &mut Limits::default()).is_err());
}
