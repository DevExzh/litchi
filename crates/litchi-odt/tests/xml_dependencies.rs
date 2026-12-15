//! This crate consumes both XML dependencies with default features disabled.

use litchi_odf_common::{OwnedPackage, core::PackageWriter, signature::DocumentSigner};
use xml_minifier::{minified_xml, minified_xml_format, minified_xml_str};

#[test]
fn signing_and_template_apis_are_available_without_defaults() {
    let _: fn(&OwnedPackage) -> _ = OwnedPackage::verify_document_signatures;
    let _: fn(&mut PackageWriter, DocumentSigner) -> _ = PackageWriter::set_document_signer;
    let _: fn(&mut PackageWriter) -> _ = PackageWriter::clear_document_signer;

    let content = minified_xml!("fixtures/libreoffice-master-document-content.xml");
    assert!(content.contains("<office:document-content"));
    assert_eq!(minified_xml_str!("<root></root>"), "<root/>");
    assert_eq!(
        minified_xml_format!("<root>{}</root>", "text"),
        "<root>text</root>"
    );
}
