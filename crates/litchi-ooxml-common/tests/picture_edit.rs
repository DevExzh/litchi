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
#[test]
fn inserting_a_preview_preserves_a_foreign_image_prefix() {
    let xml=br#"<a:blip xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:img="urn:foreign" img:flag="stay"><a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="svg"/></a:ext></a:extLst></a:blip>"#;
    let next = Blip::read(xml, 0)
        .unwrap()
        .replace(xml, "a&b", Some("c&d"), false);
    let text = std::str::from_utf8(&next).unwrap();
    assert_eq!(text.matches("xmlns:img=").count(), 1, "{text}");
    assert!(text.contains(r#"xmlns:img="urn:foreign" img:flag="stay""#));
    let reread = Blip::read(&next, 0).unwrap();
    assert_eq!(reread.raster(), Some("a&b"));
    assert_eq!(reread.svg(), Some("c&d"));
}
