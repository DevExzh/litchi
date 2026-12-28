use litchi_docx::Package;

#[test]
fn first_header_is_stable_including_staged_headers() {
    let bytes = include_bytes!("../../../test-data/ooxml/docx/Headers.docx");
    let header = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header";
    for _ in 0..24 {
        let doc = Package::from_bytes(bytes).unwrap();
        let mut edit = doc.edit().unwrap();
        assert_eq!(edit.related_part(header).unwrap().unwrap().1, "rId6");
        let mut add = || {
            edit.add_related_part(
                "urn:related",
                "",
                "item",
                ".xml",
                "application/xml",
                b"<x/>".to_vec(),
            )
            .unwrap()
        };
        let first = add();
        add();
        assert_eq!(edit.related_part("urn:related").unwrap(), Some(first));
    }
}
