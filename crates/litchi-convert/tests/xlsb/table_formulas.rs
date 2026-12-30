//! References to a worksheet table that the XLSX exporter cannot carry.

use litchi_convert::{Category, FileFormat, Location, Options, Reason, convert};
use litchi_opc::{OpcPackage, PackURI};
use litchi_xlsb::raw::{Encoder, Limits, Records, kind};

const BOOK: &[u8] =
    include_bytes!("../../../../test-data/microsoft-office/excel/excel-values-formulas-chart.xlsb");

#[test]
fn missing_table_keeps_the_cache_and_names_the_cell_on_another_tab() {
    let result = convert(BOOK, FileFormat::Xlsx, &Options::new()).unwrap();
    let losses = result
        .report
        .findings_in(Category::Formulas)
        .collect::<Vec<_>>();
    assert_eq!(losses.len(), 1);
    assert_eq!(losses[0].reason, Reason::CachedValueOnly);
    assert_eq!(
        losses[0].location,
        Location::Cell {
            sheet: 2,
            row: 3,
            column: 1
        }
    );
    let opc = OpcPackage::from_bytes(&result.output, Default::default()).unwrap();
    let part = opc
        .get_part(&PackURI::new("/xl/worksheets/sheet3.xml").unwrap())
        .unwrap();
    let xml = std::str::from_utf8(part.blob()).unwrap();
    assert!(xml.contains(r#"<c r="B4"><v>14</v></c>"#), "{xml}");
    assert!(xml.contains("<f>Sheet1!D6</f>"));
}

fn formula(tokens: &[u8]) -> Vec<u8> {
    litchi_xlsb::formula::ParsedFormula {
        rgce: tokens.to_vec(),
        rgcb: Vec::new(),
    }
    .to_bytes(Limits::DEFAULT)
    .unwrap()
}

#[test]
fn absent_table_invalidates_names_and_rules_using_them() {
    let mut opc = OpcPackage::from_bytes(BOOK, Default::default()).unwrap();
    // A PtgList for all of Table1 renders as a bare name, without brackets.
    let list = [0x18, 0x19, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0];
    let alias = [0x23, 1, 0, 0, 0];
    let sum = [&[0x23, 2, 0, 0, 0][..], &[0x42, 1, 4, 0]].concat();
    for path in ["/xl/workbook.bin", "/xl/worksheets/sheet1.bin"] {
        let part = opc.get_part_mut(&PackURI::new(path).unwrap()).unwrap();
        let mut bytes = Vec::new();
        let mut writer = Encoder::new(&mut bytes, Limits::DEFAULT);
        for record in Records::new(part.blob(), Limits::DEFAULT) {
            let r = record.unwrap();
            let mut data = r.payload().to_vec();
            if r.kind() == kind::CALC_PROP {
                for (name, tokens) in [("AllItems", list.as_slice()), ("Alias", alias.as_slice())] {
                    let mut entry = vec![0; 5];
                    entry.extend(u32::MAX.to_le_bytes());
                    entry.extend(u32::try_from(name.len()).unwrap().to_le_bytes());
                    entry.extend(name.encode_utf16().flat_map(u16::to_le_bytes));
                    entry.extend(formula(tokens));
                    entry.extend(u32::MAX.to_le_bytes());
                    writer.write_record(kind::NAME, &entry).unwrap();
                }
            } else if r.kind() == kind::BEGIN_CF_RULE {
                data[30..34].copy_from_slice(&u32::try_from(sum.len()).unwrap().to_le_bytes());
                data.truncate(46);
                data.extend(formula(&sum));
            } else if r.kind() == kind::BEGIN_COND_FORMATTING {
                let mut validation = [7u32, 1, 1, 4, 8, 8]
                    .into_iter()
                    .flat_map(u32::to_le_bytes)
                    .collect::<Vec<_>>();
                validation.extend([255; 16]);
                validation.extend(formula(&sum));
                validation.extend([0; 8]);
                let mut header = [0; 18];
                header[14] = 1;
                writer.write_record(kind::BEGIN_D_VALS, &header).unwrap();
                writer.write_record(kind::D_VAL, &validation).unwrap();
                writer.write_record(kind::END_D_VALS, &[]).unwrap();
            }
            writer.write_record(r.kind(), &data).unwrap();
        }
        part.set_blob(bytes);
    }
    let mut input = Vec::new();
    opc.write_to(&mut input).unwrap();
    let book = litchi_xlsb::Package::from_bytes(&input).unwrap();
    let source = book.workbook().unwrap();
    assert_eq!(
        source.defined_name_entries().unwrap()[0].formula.as_deref(),
        Some("Table1")
    );
    assert_eq!(
        source.worksheet(0).unwrap().data_validations()[0]
            .formula1
            .as_deref(),
        Some("SUM(Alias)")
    );
    let result = convert(&input, FileFormat::Xlsx, &Options::new()).unwrap();
    assert_eq!(result.report.findings_in(Category::DefinedNames).count(), 2);
    for category in [Category::ConditionalFormatting, Category::DataValidation] {
        assert!(
            result
                .report
                .findings_in(category)
                .any(|f| f.location == Location::SheetObject { sheet: 1, index: 0 }),
            "{category:?}"
        );
    }
    assert!(result.report.findings_in(Category::Cells).next().is_none());
}

#[test]
fn xlsb_source_warnings_include_each_affected_sheet_even_without_samples() {
    let options = Options::new().limits(litchi_convert::Limits::new().max_findings(0));
    let result = convert(BOOK, FileFormat::Xlsx, &options).unwrap();
    assert!(result.report.findings().is_empty());
    for (category, sheet) in [(Category::WorksheetTables, 1), (Category::Formulas, 2)] {
        assert!(result.report.xlsb_warnings().any(|(f, n)|
            f.category == category && n == 1 &&
            matches!(f.location, Location::Cell {sheet: i, ..} | Location::Sheet {sheet: i} if i == sheet)));
    }
}
