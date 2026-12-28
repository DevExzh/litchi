//! Revisions with different unsupported owners are diagnosed in document order.
use super::{NAMESPACES, package};
use crate::{Key, props};

#[test]
fn selected_revision_order() {
    let xml = format!(
        r#"<w:document {NAMESPACES}><w:body>
        <w:p><w:pPr><w:rPr><w:moveFrom w:id="1" w:author="A"/></w:rPr></w:pPr></w:p>
        <w:p><w:pPr><w:rPr><w:moveTo w:id="2" w:author="A"/></w:rPr></w:pPr></w:p>
        <w:sectPr/></w:body></w:document>"#
    );
    let file = crate::open_bytes(package(&xml, None)).unwrap();
    for _ in 0..24 {
        let error = file
            .set("/revision", props! { Key::wire("action") => "accept" })
            .unwrap_err();
        assert!(
            error.message().contains("Paragraph Mark Move From"),
            "{error}"
        );
    }
}
