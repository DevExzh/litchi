use super::to_docx;

#[test]
fn columns_without_widths_share_the_text_area() {
    let table = |column: &str, width: &str| {
        let xml = format!(
            r#"<office:document office:mimetype="application/vnd.oasis.opendocument.text" office:version="1.3" xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"><office:automatic-styles><style:style style:name="T" style:family="table"><style:table-properties {width}/></style:style><style:style style:name="C" style:family="table-column"><style:table-column-properties style:column-width="1in"/></style:style></office:automatic-styles><office:body><office:text><table:table table:name="T" table:style-name="T"><table:table-column/><table:table-column {column}/><table:table-row><table:table-cell><text:p>a</text:p></table:table-cell><table:table-cell><text:p>b</text:p></table:table-cell></table:table-row></table:table></office:text></office:body></office:document>"#
        );
        let package = to_docx(xml.as_bytes());
        let uri = litchi_opc::packuri::PackURI::new("/word/document.xml").unwrap();
        let part = package.opc_package().get_part(&uri).unwrap();
        String::from_utf8(part.blob().to_vec()).unwrap()
    };
    // Word cannot lay out a grid of zero-width columns.
    let equal = table("", "");
    assert!(equal.contains("<w:tblGrid><w:gridCol/><w:gridCol/></w:tblGrid>"));
    assert!(equal.contains(r#"<w:tblW w:w="5000" w:type="pct"/>"#));
    assert!(equal.contains(r#"<w:tblLayout w:type="fixed"/>"#));
    let half = r#"style:rel-width="50%""#;
    assert!(table("", half).contains(r#"<w:tblW w:w="2500" w:type="pct"/>"#));
    let measured = r#"table:style-name="C""#;
    let indent = table(measured, r#"table:align="left" fo:margin-left="3in""#);
    assert!(indent.contains(r#"<w:gridCol w:w="4212"/>"#), "{indent}");
    let crowded = table(measured, r#"style:width="1in""#);
    assert!(!crowded.contains("<w:gridCol/>"), "{crowded}");
    assert!(!crowded.contains(r#"<w:gridCol w:w="1440"/>"#), "{crowded}");
    // The page has 9,972 twips between its margins.
    for (width, left) in [("", 8532), (half, 3546), (r#"style:width="3in""#, 2880)] {
        let mixed = table(r#"table:style-name="C""#, width);
        assert!(
            mixed.contains(&format!(
                r#"<w:tblGrid><w:gridCol w:w="{left}"/><w:gridCol w:w="1440"/></w:tblGrid>"#
            )),
            "{mixed}"
        );
        assert!(mixed.contains(&format!(r#"<w:tcW w:w="{left}" w:type="dxa"/>"#)));
        assert!(mixed.contains(r#"<w:tblLayout w:type="fixed"/>"#));
    }
}

#[test]
fn nested_and_header_tables_use_their_own_available_space() {
    use litchi_docx::compose::{self, Block};

    let mixed = r#"<table:table>
        <table:table-column table:style-name="C"/><table:table-column table:number-columns-repeated="2"/>
        <table:table-row><table:table-cell table:number-columns-repeated="3"><text:p>x</text:p></table:table-cell></table:table-row>
        </table:table>"#;
    let source = format!(
        r#"<office:document office:mimetype="application/vnd.oasis.opendocument.text" office:version="1.3"
        xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
        xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0">
        <office:automatic-styles>
        <style:style style:name="C" style:family="table-column"><style:table-column-properties style:column-width="1in"/></style:style>
        <style:style style:name="Outer" style:family="table-column"><style:table-column-properties style:column-width="4in"/></style:style>
        </office:automatic-styles>
        <office:master-styles><style:master-page style:name="Standard"><style:header>{mixed}</style:header></style:master-page></office:master-styles>
        <office:body><office:text><table:table><table:table-column table:style-name="Outer"/>
        <table:table-row><table:table-cell>{mixed}<text:p/></table:table-cell></table:table-row></table:table>
        </office:text></office:body></office:document>"#
    );
    let (doc, _) = compose::read(&to_docx(source.as_bytes())).unwrap();
    let Block::Table(outer) = &doc.body[0] else {
        panic!("missing outer table")
    };
    let Block::Table(inner) = &outer.rows[0].cells[0].blocks[0] else {
        panic!("missing nested table")
    };
    assert_eq!(inner.grid, [1440, 2160, 2160]);
    let Block::Table(header) = &doc.sections[0].headers.default.as_ref().unwrap()[0] else {
        panic!("missing header table")
    };
    assert_eq!(header.grid, [1440, 4266, 4266]);
}
