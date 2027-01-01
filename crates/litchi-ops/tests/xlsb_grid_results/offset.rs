//! An unresolved OFFSET must not move another operand's dependency.

use super::{File, Key, Records, cached, kind, patch, props, value};
use litchi_core::sheet::CellValue;
use litchi_xlsb::builder::{Builder, Worksheet};
use litchi_xlsb::package::table::{Column, Range, Table};

fn formula(text: &str, result: f64) -> CellValue {
    CellValue::Formula {
        formula: text.to_owned(),
        cached_value: Some(Box::new(CellValue::Float(result))),
        is_array: false,
        array_range: None,
    }
}

fn open(mut builder: Builder) -> File {
    litchi_ops::open_bytes(builder.build().unwrap().to_bytes().unwrap()).unwrap()
}

fn chain(table: bool) -> File {
    let mut data = Worksheet::new("Dat");
    data.set_cell(0, 0, "Q");
    data.set_cell(1, 0, 6.0);
    let mut calc = Worksheet::new("Cal");
    if table {
        data.add_table(Table {
            id: 1,
            name: Some("Ta".into()),
            display_name: Some("Ta".into()),
            range: Range {
                last_row: 1,
                ..Range::default()
            },
            header_row_count: 1,
            columns: vec![Column {
                id: 1,
                caption: Some("Q".into()),
                ..Column::default()
            }],
            ..Table::default()
        })
        .unwrap();
        // SUM(Ta[Q]) with the first worksheet at XTI 2.
        let tokens = vec![
            0x18, 0x19, 2, 0, 1, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0x19, 0x10, 0, 0,
        ];
        calc.set_cell_formula_binary(
            0,
            6,
            CellValue::Float(6.0),
            litchi_xlsb::ParsedFormula {
                rgce: tokens,
                rgcb: Vec::new(),
            },
            false,
            0,
        );
    } else {
        calc.set_cell(0, 6, formula("Dat!A2", 6.0));
    }
    let mut report = Worksheet::new("Par");
    report.set_cell(6, 2, formula("Cal!G1+1", 7.0));
    report.set_cell(8, 2, formula("OFFSET(Dat!A1,1,0)", 6.0));
    let mut builder = Builder::new();
    builder.add_worksheet(data);
    builder.add_worksheet(calc);
    builder.add_worksheet(report);
    open(builder)
}

#[test]
fn deleting_a_table_invalidates_the_reader_before_offset() {
    let file = chain(true)
        .set("/Cal/G2", props! {Key::wire("value") => 1})
        .unwrap();
    assert_eq!(cached(&file, "/Par/C7").as_deref(), Some("7"));
    assert_eq!(cached(&file, "/Par/C9").as_deref(), Some("6"));
    let edited = file.remove("/Dat").unwrap();
    assert_eq!(cached(&edited, "/Cal/G1"), None);
    assert_eq!(cached(&edited, "/Par/C7"), None);
}

#[test]
fn deleting_a_plain_sheet_invalidates_the_reader_before_offset() {
    let file = chain(false);
    assert_eq!(cached(&file, "/Par/C7").as_deref(), Some("7"));
    let edited = file.remove("/Dat").unwrap();
    assert_eq!(cached(&edited, "/Par/C7"), None);
}

#[test]
fn an_already_deleted_base_does_not_hide_an_ordinary_cell_edit() {
    let mut sheet = Worksheet::new("Cal");
    sheet.set_cell(0, 0, 6.0);
    sheet.set_cell(0, 1, formula("A1+1", 7.0));
    // The writer reserves XTI 1 for the deleted-sheet marker.
    sheet.set_cell_formula_binary(
        1,
        1,
        CellValue::Error("#REF!".into()),
        litchi_xlsb::ParsedFormula {
            rgce: vec![
                0x3a, 1, 0, 0, 0, 0, 0, 0, 0, 0x1e, 1, 0, 0x1e, 0, 0, 0x42, 3, 78, 0,
            ],
            rgcb: Vec::new(),
        },
        false,
        0,
    );
    let mut builder = Builder::new();
    builder.add_worksheet(sheet);
    let file = open(builder);
    assert_eq!(cached(&file, "/Cal/B1").as_deref(), Some("7"));
    let edited = file
        .set("/Cal/A1", props! {Key::wire("value") => 3})
        .unwrap();
    assert_eq!(cached(&edited, "/Cal/B1"), None);
    // The error value reads no cell, so an unrelated edit keeps it.
    assert!(cached(&file, "/Cal/B2").is_some());
    assert_eq!(cached(&edited, "/Cal/B2"), cached(&file, "/Cal/B2"));
}

#[test]
fn an_external_offset_does_not_shift_an_earlier_operand_in_the_same_formula() {
    let mut sheet = Worksheet::new("Host");
    sheet.set_cell(0, 0, 1.0);
    sheet.set_cell(0, 1, formula("A1+OFFSET(Host!A1,1,0)", 7.0));
    let mut builder = Builder::new();
    builder.add_worksheet(sheet);
    builder
        .add_external_link(
            litchi_xlsb::external_link::Link::workbook(
                "file:///inert/book.xlsx",
                vec!["Data".into()],
                Vec::new(),
            )
            .unwrap(),
        )
        .unwrap();
    let file = patch(&open(builder), "/xl/workbook.bin", |data| {
        let mut out = data.to_vec();
        let mut records = Records::new(data, Default::default());
        while let Some(r) = records.next() {
            let record = r.unwrap();
            if record.kind() == kind::EXTERN_SHEET {
                // Resolve XTI 2 through the external workbook.
                let at = records.offset() - record.len() + 4 + 2 * 12;
                out[at..at + 4].copy_from_slice(&1u32.to_le_bytes());
            }
        }
        out
    });
    assert!(
        value(&file, "/Host/B1", "formula")
            .unwrap()
            .contains("book.xlsx]Data")
    );
    assert_eq!(cached(&file, "/Host/B1").as_deref(), Some("7"));
    let edited = file
        .set("/Host/A1", props! {Key::wire("value") => 3})
        .unwrap();
    assert_eq!(cached(&edited, "/Host/B1"), None);
    let edited = file
        .set("/Host/C3", props! {Key::wire("value") => 3})
        .unwrap();
    assert_eq!(cached(&edited, "/Host/B1").as_deref(), Some("7"));
}
