use litchi_odt::flat::Document;
const VALUES: &str = include_str!("../../../test-data/odf/odt/uncached-values.fodt");

#[test]
fn empty_fields_and_cells_use_the_writer_display() {
    // Writer separates cells with tabs, while body text exposes one block per line.
    let expected = "Day 2025-04-06\n9,876.50\n12.5%";
    for source in [
        VALUES.to_owned(),
        VALUES.replace("><text:p/></table:table-cell>", "/>"),
        VALUES.replace("<text:p/>", "<text:p></text:p>"),
    ] {
        let flat = Document::from_bytes(source.as_bytes()).unwrap();
        assert_eq!(flat.text().unwrap(), expected);
        let package = flat.to_package().unwrap();
        let document = package.document().unwrap();
        assert_eq!(document.text().unwrap(), expected);
        let mut bytes = Vec::new();
        document
            .write_text_to(&mut bytes, Default::default())
            .unwrap();
        assert_eq!(bytes, expected.as_bytes());
        assert_eq!(flat.to_bytes(), source.as_bytes());
    }
}

#[test]
fn existing_results_and_unsupported_formats_are_unchanged() {
    let source = VALUES
        .replace(
            "style:data-style-name=\"Day\"/>",
            "style:data-style-name=\"Day\">Yesterday</text:date>",
        )
        .replacen("<text:p/>", "<text:p>Cached</text:p>", 1)
        .replace("decimal-places=\"1\"", "decimal-places=\"1000000\"");
    let doc = Document::from_bytes(source.as_bytes()).unwrap();
    assert_eq!(doc.text().unwrap(), "Day Yesterday\nCached\n");
}
