//! Excel can share a formula over a range with gaps before its first member.

use litchi_convert::{Category, FileFormat, Location, OnLoss, Options, Reason, convert};
use litchi_opc::{OpcPackage, PackURI};
use litchi_xlsb::builder::{Builder, Worksheet};
use litchi_xlsb::raw::{Encoder, Limits, Records, kind};

fn grouped_sheet(array: bool, last_column: u32) -> Vec<u8> {
    let mut builder = Builder::new();
    let mut sheet = Worksheet::new("Group");
    sheet.set_cell(0, 0, 42.0);
    if array {
        sheet.set_array_formula(0, 1, 1, 1, "A1:A2").unwrap();
    } else {
        sheet.set_shared_formula(0, 1, 1, 1, "A1").unwrap();
        sheet.set_shared_formula(0, 2, 1, 2, "D1").unwrap();
    }
    builder.add_worksheet(sheet);
    let mut other = Worksheet::new("Other");
    other.set_cell(0, 0, 17.0);
    builder.add_worksheet(other);
    let mut opc = builder.build().unwrap().into_opc();
    let uri = PackURI::new("/xl/worksheets/sheet1.bin").unwrap();
    let part = opc.get_part_mut(&uri).unwrap();
    let mut bytes = Vec::new();
    let mut writer = Encoder::new(&mut bytes, Limits::DEFAULT);
    for record in Records::new(part.blob(), Limits::DEFAULT) {
        let record = record.unwrap();
        let mut payload = record.payload().to_vec();
        if matches!(record.kind(), kind::ARR_FMLA | kind::SHR_FMLA) {
            // Leave the PtgExp targets intact, even where the rectangles overlap.
            payload[8..12].fill(0);
            payload[12..16].copy_from_slice(&last_column.to_le_bytes());
        }
        writer.write_record(record.kind(), &payload).unwrap();
    }
    part.set_blob(bytes);
    let mut output = Vec::new();
    opc.write_to(&mut output).unwrap();
    output
}

fn sheet_xml(output: &[u8], index: u8) -> String {
    let opc = OpcPackage::from_bytes(output, Default::default()).unwrap();
    let uri = PackURI::new(format!("/xl/worksheets/sheet{index}.xml")).unwrap();
    String::from_utf8(opc.get_part(&uri).unwrap().blob().to_vec()).unwrap()
}

#[test]
fn shared_formulas_expand_from_the_actual_anchor_and_keep_unrelated_cells() {
    let input = grouped_sheet(false, 2);
    let result = convert(&input, FileFormat::Xlsx, &Options::new()).unwrap();
    let xml = sheet_xml(&result.output, 1);
    assert!(xml.contains("<v>42</v>"), "{xml}");
    assert!(xml.contains("<f>A1</f>"), "{xml}");
    assert!(xml.contains("<f>A2</f>"), "{xml}");
    assert!(xml.contains("<f>D1</f>"), "{xml}");
    assert!(xml.contains("<f>D2</f>"), "{xml}");
    assert!(result.report.findings_in(Category::Cells).next().is_none());
}

#[test]
fn unreadable_groups_report_the_worksheet_and_keep_other_sheets() {
    // Shared anchor outside its range, and array anchor away from the corner.
    for input in [grouped_sheet(false, 0), grouped_sheet(true, 1)] {
        let result = convert(&input, FileFormat::Xlsx, &Options::new()).unwrap();
        assert!(
            result
                .report
                .findings_in(Category::Cells)
                .any(|f| f.reason == Reason::UnreadableSource
                    && f.location == Location::Sheet { sheet: 0 })
        );
        assert!(sheet_xml(&result.output, 2).contains("<v>17</v>"));
        assert!(
            convert(
                &input,
                FileFormat::Xlsx,
                &Options::new().on_loss(OnLoss::Fail)
            )
            .is_err()
        );
    }
}

#[test]
fn an_opaque_formula_with_a_text_result_reports_the_lost_formula() {
    let mut builder = Builder::new();
    let mut sheet = Worksheet::new("Cached");
    sheet.set_cell_formula_binary(
        0,
        0,
        litchi_core::sheet::CellValue::String("answer".into()),
        litchi_xlsb::formula::ParsedFormula {
            rgce: vec![litchi_xlsb::formula::ptg_types::PTG_NAME, 2, 0, 0, 0],
            rgcb: Vec::new(),
        },
        false,
        0,
    );
    builder.add_worksheet(sheet);
    let input = builder.build().unwrap().to_bytes().unwrap();
    let result = convert(&input, FileFormat::Xlsx, &Options::new()).unwrap();
    assert!(
        result
            .report
            .findings_in(Category::Formulas)
            .any(|f| f.reason == Reason::CachedValueOnly
                && f.location
                    == Location::Cell {
                        sheet: 0,
                        row: 0,
                        column: 0
                    })
    );
}

#[test]
fn deleted_sheet_names_keep_their_reference_error_in_spreadsheetml() {
    use litchi_xlsb::named_ranges::{Definition, area3d_formula};
    let mut builder = Builder::new();
    builder.add_worksheet(Worksheet::new("Keys"));
    // The builder reserves external sheet index one for deleted sheets.
    let mut area = area3d_formula(0, 0, 3, 0, 2).unwrap();
    area[1..3].copy_from_slice(&1u16.to_le_bytes());
    let cell = vec![0x3a, 1, 0, 54, 0, 0, 0, 4, 0];
    for (name, tokens) in [("FormerArea", area), ("FormerCell", cell)] {
        builder.add_named_range(Definition::new(name.to_owned(), None).with_formula(tokens));
    }
    let book = builder.build().unwrap();
    let source = book.workbook().unwrap();
    let names = source.defined_name_entries().unwrap();
    assert_eq!(names[0].formula.as_deref(), Some("#REF!$A$1:$C$4"));
    assert_eq!(names[1].formula.as_deref(), Some("#REF!$E$55"));
    let result = convert(&book.to_bytes().unwrap(), FileFormat::Xlsx, &Options::new()).unwrap();
    assert!(
        result
            .report
            .findings_in(Category::DefinedNames)
            .next()
            .is_none()
    );
    let opc = OpcPackage::from_bytes(&result.output, Default::default()).unwrap();
    let part = opc
        .get_part(&PackURI::new("/xl/workbook.xml").unwrap())
        .unwrap();
    let xml = std::str::from_utf8(part.blob()).unwrap();
    for name in ["FormerArea", "FormerCell"] {
        assert!(
            xml.contains(&format!(r#"name="{name}">#REF!</definedName>"#)),
            "{xml}"
        );
    }
}
