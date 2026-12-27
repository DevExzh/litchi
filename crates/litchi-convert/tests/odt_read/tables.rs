use super::to_docx;

#[test]
fn columns_without_widths_share_the_text_area() {
    let table = |column: &str| {
        let xml = format!(
            r#"<office:document office:mimetype="application/vnd.oasis.opendocument.text" office:version="1.3" xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"><office:automatic-styles><style:style style:name="C" style:family="table-column"><style:table-column-properties style:column-width="1in"/></style:style></office:automatic-styles><office:body><office:text><table:table table:name="T"><table:table-column/><table:table-column {column}/><table:table-row><table:table-cell><text:p>a</text:p></table:table-cell><table:table-cell><text:p>b</text:p></table:table-cell></table:table-row></table:table></office:text></office:body></office:document>"#
        );
        let package = to_docx(xml.as_bytes());
        let uri = litchi_opc::packuri::PackURI::new("/word/document.xml").unwrap();
        let part = package.opc_package().get_part(&uri).unwrap();
        String::from_utf8(part.blob().to_vec()).unwrap()
    };
    // Word cannot lay out a grid of zero-width columns.
    let equal = table("");
    assert!(equal.contains("<w:tblGrid><w:gridCol/><w:gridCol/></w:tblGrid>"));
    assert!(equal.contains(r#"<w:tblW w:w="5000" w:type="pct"/>"#));
    assert!(equal.contains(r#"<w:tblLayout w:type="fixed"/>"#));
    let mixed = table(r#"table:style-name="C""#);
    assert!(mixed.contains(r#"<w:tblGrid><w:gridCol/><w:gridCol w:w="1440"/></w:tblGrid>"#));
    assert!(!mixed.contains("tblLayout"));
}
