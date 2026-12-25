//! The cell a conditional format over several areas counts from.

#![cfg(feature = "sheet")]

use litchi_convert::{FileFormat, Options, convert};

/// Excel wrote this rule for `B3:C6 F1:G2` with a formula about B1, the
/// corner of the box around both areas. It is stated as a plain formula
/// here, which every workbook format can hold.
fn workbook() -> Vec<u8> {
    let bytes = include_bytes!("../../../test-data/ooxml/xlsx/conditional_fmt_origin.xlsx");
    let mut package = litchi_opc::OpcPackage::from_bytes(bytes, Default::default()).unwrap();
    let uri = litchi_opc::PackURI::new("/xl/worksheets/sheet1.xml").unwrap();
    let blob = package.get_part(&uri).unwrap().blob();
    let xml = std::str::from_utf8(blob).unwrap();
    assert!(xml.contains(r#"sqref="B3:C6 F1:G2""#));
    let changed = xml
        .replace(r#"type="containsText""#, r#"type="expression""#)
        .replace(r#" operator="containsText" text="BAC""#, "")
        .replace(r#" dxfId="0""#, "");
    assert_ne!(changed, xml);
    package
        .replace_part_payloads(vec![(uri, changed.into_bytes())])
        .unwrap();
    let mut output = Vec::new();
    package.write_to(&mut output).unwrap();
    output
}

fn rule(xlsx: &[u8]) -> (Vec<String>, String) {
    let package = litchi_xlsx::Package::from_bytes(xlsx).unwrap();
    let book = package.workbook();
    let sheet = book.sheets().next().unwrap();
    let formats = sheet.conditional_formattings().unwrap();
    assert_eq!(formats.len(), 1);
    (
        formats[0]
            .ranges
            .iter()
            .map(|range| range.as_str().to_owned())
            .collect(),
        formats[0].rules[0].formulas[0].clone(),
    )
}

#[test]
fn a_formula_counts_from_the_corner_around_all_areas() {
    let source = workbook();
    let expected = r#"NOT(ISERROR(SEARCH("BAC",B1)))"#;
    assert_eq!(
        rule(&source),
        (
            vec!["B3:C6".to_owned(), "F1:G2".to_owned()],
            expected.to_owned()
        )
    );

    // B1 is that corner, so the stored reference has no offset.
    let xls = convert(&source, FileFormat::Xls, &Options::new())
        .unwrap()
        .output;
    let reader = litchi_xls::raw::Reader::new(std::io::Cursor::new(&xls)).unwrap();
    let sheet = reader.xls_worksheet(0).unwrap();
    let tokens = sheet.conditional_formattings()[0].rules()[0].formula1_tokens();
    let same_cell = [0x4c, 0, 0, 0, 0xc0];
    assert!(tokens.windows(5).any(|w| w == same_cell), "{tokens:x?}");

    let xlsb = convert(&source, FileFormat::Xlsb, &Options::new())
        .unwrap()
        .output;
    let package = litchi_xlsb::Package::from_bytes(&xlsb).unwrap();
    let edit = package.edit_conditional_formats().unwrap();
    let formats = edit.formats(0).unwrap();
    let tokens = &formats[0].rules[0].formulas[0];
    let same_cell = [0x4c, 0, 0, 0, 0, 0, 0xc0];
    assert!(tokens.windows(7).any(|w| w == same_cell), "{tokens:x?}");
    assert_eq!(formats[0].rules[0].formula_texts, [expected]);

    for bytes in [xls, xlsb] {
        let back = convert(&bytes, FileFormat::Xlsx, &Options::new()).unwrap();
        assert_eq!(rule(&back.output), rule(&source));
    }
}
