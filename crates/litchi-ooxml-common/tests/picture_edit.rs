//! A scoped replacement reads only the supplied blip, with its inherited bindings.
use litchi_ooxml_common::picture::Blip;
use quick_xml::events::BytesStart;
use quick_xml::name::NamespaceResolver;

#[test]
fn scoped_blip_offsets_do_not_require_the_preceding_xml() {
    let mut scope = NamespaceResolver::default();
    let mut parent = BytesStart::new("fill");
    parent.push_attribute((
        "xmlns:d",
        "http://schemas.openxmlformats.org/drawingml/2006/main",
    ));
    parent.push_attribute((
        "xmlns:rel",
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    ));
    scope.push(&parent).unwrap();
    let prefix = b"</previous>";
    let xml = [prefix.as_slice(), br#"<d:blip rel:embed="old"/>"#].concat();
    let blip = Blip::scoped(&xml, 0, prefix.len(), Some(&scope)).unwrap();
    assert_eq!(blip.raster(), Some("old"));
    assert_eq!(
        blip.replace(&xml, "new", None, false),
        br#"</previous><d:blip rel:embed="new"/>"#
    );
}
