//! Named style publications use the same namespace check as automatic styles.
use litchi_odf_common::{
    constants,
    core::{
        AuthoredXmlFragment, OwnedPackage, PackageWriter, StreamingArchiveLimits, XmlSourcePart,
        XmlSplicePublication, rebuild_package_with_xml_splices,
    },
    drawing::style::check_prefixes,
};

#[test]
fn named_style_cannot_publish_an_aliased_duplicate() {
    let old = r#"<s:text-properties f:font-weight="normal"/>"#;
    let source = format!(
        r#"<o:document-styles xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
        xmlns:s="urn:oasis:names:tc:opendocument:xmlns:style:1.0"
        xmlns:f="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"
        xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0">
        <o:styles><s:style s:name="Example" s:family="text">{old}</s:style></o:styles></o:document-styles>"#
    );
    let source = source
        .replace("\n        xmlns", " xmlns")
        .replace(">\n        <", "><");
    let mut writer = PackageWriter::new(StreamingArchiveLimits::default());
    writer.set_mimetype(constants::ODF_TEXT).unwrap();
    writer.add_file("styles.xml", source.as_bytes()).unwrap();
    let package = OwnedPackage::from_bytes(writer.finish_to_bytes().unwrap()).unwrap();
    let part = XmlSourcePart::load(&package, "styles.xml").unwrap();
    let at = source.find(old).unwrap();
    let range = part
        .checked_range(at..at + old.len(), old.as_bytes())
        .unwrap();
    let mut publication = XmlSplicePublication::new(part);
    let bad = AuthoredXmlFragment::markup(
        br#"<s:text-properties f:font-weight="normal" fo:font-weight="bold"/>"#.to_vec(),
    )
    .unwrap();
    publication.replace(range, bad).unwrap();
    let error =
        rebuild_package_with_xml_splices(&package, vec![publication], 2 * 1024 * 1024).unwrap_err();
    assert!(error.to_string().contains("consistent prefix"), "{error}");
}

#[test]
fn repeated_bindings_and_single_nonstandard_prefixes_are_safe() {
    let ns = litchi_odf_common::namespace::FONS;
    let xml = format!(r#"<a xmlns:f="{ns}"><b xmlns:f="{ns}" f:font-weight="bold"/></a>"#);
    check_prefixes(&xml).unwrap();
    assert!(
        check_prefixes(&format!(
            r#"<a xmlns:f="{ns}"><b xmlns:f="urn:other"/></a>"#
        ))
        .is_err()
    );
    assert!(check_prefixes(&xml.replace("<b xmlns:f=", "<b xmlns:other=")).is_err());
}
