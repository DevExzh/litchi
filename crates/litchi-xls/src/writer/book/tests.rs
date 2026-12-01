use super::*;
use litchi_core::sheet::Cell as _;
use litchi_sheet::formula::text;

fn formula(text: &str) -> Option<Box<Formula>> {
    Some(Box::new(Formula::parse(text).unwrap()))
}

fn cell(row: u32, column: u32, value: Value) -> Cell {
    Cell {
        row,
        column,
        xf: 0,
        value,
        formula: None,
    }
}

fn two_sheet_book() -> Book {
    let mut first = Sheet::new("Data");
    first.cells = vec![
        cell(0, 0, Value::Number(2.0)),
        cell(0, 1, Value::Text(RichText::plain("label"))),
        Cell {
            formula: formula("A1*Rate"),
            ..cell(1, 0, Value::Number(0.5))
        },
        Cell {
            formula: formula("Other!B2+1"),
            ..cell(2, 0, Value::Number(8.0))
        },
        Cell {
            formula: formula("_xlfn.CONCAT(B1,\"x\")"),
            ..cell(3, 0, Value::Text(RichText::plain("labelx")))
        },
    ];
    first.rows.insert(
        1,
        RowInfo {
            outline: 2,
            hidden: true,
            ..RowInfo::default()
        },
    );
    first.columns.push(ColumnInfo {
        first: 2,
        last: 3,
        width: Some(12.0),
        hidden: false,
        outline: 1,
        collapsed: false,
        xf: None,
    });
    let mut second = Sheet::new("Other");
    second.visibility = Visibility::Hidden;
    second.cells = vec![cell(1, 1, Value::Number(7.0))];
    let mut palette = [RGBColor::new(0, 0, 0); 56];
    palette[2] = RGBColor::new(0x12, 0x34, 0x56);
    Book {
        sheets: vec![first, second],
        names: vec![DefinedName {
            name: "Rate".to_owned(),
            builtin: None,
            scope: NameScope::Workbook,
            hidden: false,
            function: false,
            formula: Some(text::parse("0.25").unwrap()),
        }],
        palette: Some(palette),
        ..Book::default()
    }
}

#[test]
fn writes_formulas_with_cached_values_names_and_3d_references() {
    let written = write(&two_sheet_book()).unwrap();
    assert!(written.findings.is_empty(), "{:?}", written.findings);
    assert_eq!(written.summary.formulas, 3);
    let reader = written.package.reader_ref().unwrap();
    let names: Vec<&str> = reader
        .defined_name_records()
        .iter()
        .map(|name| name.name.as_str())
        .collect();
    assert!(names.contains(&"Rate"));
    assert!(names.contains(&"_xlfn.CONCAT"), "{names:?}");
    let worksheet = reader.xls_worksheet(0).unwrap();
    let cached: Vec<f64> = worksheet
        .stored_cells()
        .filter(|cell| cell.formula_bytes().is_some())
        .filter_map(|cell| match cell.value() {
            litchi_core::sheet::CellValue::Float(value) => Some(*value),
            _ => None,
        })
        .collect();
    assert_eq!(cached, [0.5, 8.0]);
    assert_eq!(
        reader.sheets()[1].visibility(),
        crate::SheetVisibility::Hidden
    );
    assert!(reader.palette().is_custom());
}

#[test]
fn formula_tokens_decode_back_to_the_expression() {
    struct Names;
    impl formula_expr::DecodeContext for Names {
        fn scope(&self, _ixti: u16) -> Option<SheetScope> {
            Some(SheetScope::Sheet("Other".to_owned()))
        }
        fn name(&self, index: u16) -> Option<formula_expr::NameTarget> {
            (index == 1).then(|| {
                formula_expr::NameTarget::Defined(NameRef {
                    scope: SheetScope::Local,
                    name: "Rate".to_owned(),
                })
            })
        }
        fn extern_name(&self, _ixti: u16, _index: u16) -> Option<formula_expr::NameTarget> {
            None
        }
    }
    let written = write(&two_sheet_book()).unwrap();
    let reader = written.package.reader_ref().unwrap();
    let worksheet = reader.xls_worksheet(0).unwrap();
    let decoded: Vec<String> = worksheet
        .stored_cells()
        .filter_map(|cell| {
            let tokens = cell.formula_bytes()?;
            let expr =
                formula_expr::decode(tokens, &[], (cell.row(), cell.column()), &Names).ok()?;
            Some(text::print(&expr))
        })
        .collect();
    assert_eq!(
        decoded[..2],
        ["A1*Rate".to_owned(), "Other!B2+1".to_owned()]
    );
}

#[test]
fn limits_become_findings() {
    let mut sheet = Sheet::new("A sheet name well beyond thirty-one characters");
    sheet.cells = vec![
        cell(70_000, 0, Value::Number(1.0)),
        Cell {
            formula: formula("Table1[Column]"),
            ..cell(0, 0, Value::Number(3.0))
        },
        cell(1, 0, Value::Text(RichText::plain("x".repeat(40_000)))),
    ];
    sheet.cells.sort_by_key(|cell| (cell.row, cell.column));
    let book = Book {
        sheets: vec![sheet],
        ..Book::default()
    };
    let written = write(&book).unwrap();
    let findings = &written.findings;
    assert!(findings.iter().any(|finding| matches!(
        finding,
        Finding::Shortened {
            limit: Limit::SheetNameLength,
            ..
        }
    )));
    assert!(findings.iter().any(|finding| matches!(
        finding,
        Finding::LimitDropped {
            item: Item::Cells,
            limit: Limit::Rows,
            ..
        }
    )));
    assert!(findings.iter().any(|finding| matches!(
        finding,
        Finding::FormulaNotEncoded {
            error: EncodeError::Reference,
            ..
        }
    )));
    assert!(findings.iter().any(|finding| matches!(
        finding,
        Finding::Shortened {
            limit: Limit::CellTextLength,
            ..
        }
    )));
    assert_eq!(written.summary.cells, 2);
    let reader = written.package.reader_ref().unwrap();
    assert_eq!(reader.sheets()[0].name().encode_utf16().count(), 31);
}

#[test]
fn sheet_features_are_added() {
    let mut sheet = Sheet::new("S");
    sheet.cells = vec![cell(0, 0, Value::Number(1.0))];
    sheet.notes.push(Note {
        row: 0,
        column: 0,
        author: "A".to_owned(),
        text: "note".to_owned(),
    });
    sheet.hyperlinks.push(Hyperlink {
        range: Range::cell(0, 0),
        target: Some("https://example.com/".to_owned()),
        location: None,
        display: None,
        tooltip: None,
    });
    sheet.validations.push(Validation {
        ranges: vec![Range::new(0, 0, 9, 0)],
        kind: ValidationKind::Whole,
        operator: CompareOp::Greater,
        formula1: Some(Expr::Number(0.0)),
        show_error: true,
        ..Validation::default()
    });
    sheet.conditional_formats.push(ConditionalFormat {
        ranges: vec![Range::new(0, 0, 9, 0)],
        rule: FormatRule::Expression(text::parse("A1>1").unwrap()),
        style: FormatStyle {
            bold: Some(true),
            ..FormatStyle::default()
        },
        stop_if_true: false,
    });
    sheet.autofilter = Some(Range::new(0, 0, 9, 0));
    let written = write(&Book {
        sheets: vec![sheet],
        ..Book::default()
    })
    .unwrap();
    assert!(written.findings.is_empty(), "{:?}", written.findings);
    assert_eq!(written.summary.notes, 1);
    assert_eq!(written.summary.hyperlinks, 1);
    assert_eq!(written.summary.validations, 1);
    assert_eq!(written.summary.conditional_formats, 1);
}

#[test]
fn rk_encodes_exact_values_only() {
    assert_eq!(rk(1.0), Some(0x0000_0006));
    assert_eq!(rk(-1.0), Some(0xFFFF_FFFE));
    assert_eq!(rk(1.25), Some((125 << 2) | 0x03));
    let decode = |rk: u32| {
        let value = if rk & 0x02 != 0 {
            f64::from((rk as i32) >> 2)
        } else {
            f64::from_bits(u64::from(rk & 0xFFFF_FFFC) << 32)
        };
        if rk & 0x01 != 0 { value / 100.0 } else { value }
    };
    for value in [0.0, 3.5, 1e10, -42.0, 123.45, 1.0 / 3.0, 65536.0] {
        if let Some(encoded) = rk(value) {
            assert_eq!(decode(encoded), value, "{value}");
        }
    }
}

#[test]
fn virtual_paths_encode() {
    assert_eq!(encode_virtual_path("book.xlsx"), "\u{1}book.xlsx");
    assert_eq!(
        encode_virtual_path("C:\\a\\b.xls"),
        "\u{1}\u{1}Ca\u{3}b.xls"
    );
}

#[test]
fn a_protected_sheet_without_object_protection_reopens() {
    let mut sheet = Sheet::new("Locked");
    sheet.cells = vec![cell(0, 0, Value::Number(1.0))];
    sheet.protection = SheetProtection {
        protected: true,
        objects: false,
        scenarios: true,
        password_hash: None,
    };
    let book = Book {
        sheets: vec![sheet],
        ..Book::default()
    };
    let written = write(&book).unwrap();
    let workbook = written.package.workbook();
    let reader = workbook.reader_ref().unwrap();
    let protection = reader.xls_worksheet(0).unwrap().protection();
    assert!(protection.is_protected());
    assert!(!protection.objects_protected());
}

/// [MS-XLS] 2.4.248: `irefAct` is the zero-based index of the selected
/// range that holds the active cell.
#[test]
fn selection_names_the_range_holding_the_active_cell() {
    let mut sheet = Sheet::new("Selected");
    sheet.cells = vec![cell(0, 0, Value::Number(1.0))];
    sheet.view.active_cell = Some((5, 4));
    sheet.view.selection = vec![Range::new(0, 0, 1, 1), Range::new(4, 4, 6, 6)];
    let book = Book {
        sheets: vec![sheet],
        ..Book::default()
    };
    let written = write(&book).unwrap();
    let stream = written.package.workbook_stream().unwrap();
    let records = litchi_biff::Records::new(&stream, litchi_biff::Limits::default()).unwrap();
    let selection = records
        .map(Result::unwrap)
        .find(|record| record.kind().get() == 0x001D)
        .expect("a SELECTION record");
    let payload = selection.payload();
    assert_eq!(u16::from_le_bytes([payload[1], payload[2]]), 5);
    assert_eq!(u16::from_le_bytes([payload[3], payload[4]]), 4);
    assert_eq!(u16::from_le_bytes([payload[5], payload[6]]), 1, "irefAct");
    let report = written.package.workbook().tolerance_report().unwrap();
    assert!(report.is_clean(), "{report:?}");
}

/// Document properties read from a `SummaryInformation` stream whose subject
/// holds an unpaired surrogate ([MS-OLEPS] 2.21, 2.23): the read repairs it
/// with a content-changing lossy decode.
fn lossy_properties() -> litchi_ole_common::property_set::SummaryProperties {
    fn u16le(value: u16) -> [u8; 2] {
        value.to_le_bytes()
    }
    fn u32le(value: usize) -> [u8; 4] {
        u32::try_from(value).unwrap().to_le_bytes()
    }
    // CodePage (PID 1, VT_I2 1252) and Subject (PID 3, VT_LPWSTR "\u{d800}").
    let codepage = [2, 0, 0, 0, 0xe4, 0x04, 0, 0];
    let mut subject = vec![0x1f, 0, 0, 0];
    subject.extend_from_slice(&u32le(2));
    subject.extend_from_slice(&u16le(0xd800));
    subject.extend_from_slice(&u16le(0));
    let table_end = 8 + 2 * 8;
    let mut section = u32le(table_end + codepage.len() + subject.len()).to_vec();
    section.extend_from_slice(&u32le(2));
    section.extend_from_slice(&u32le(1));
    section.extend_from_slice(&u32le(table_end));
    section.extend_from_slice(&u32le(3));
    section.extend_from_slice(&u32le(table_end + codepage.len()));
    section.extend_from_slice(&codepage);
    section.extend_from_slice(&subject);
    let mut stream = vec![0xfe, 0xff, 0, 0, 0, 0, 0, 0];
    stream.extend_from_slice(&[0; 16]);
    stream.extend_from_slice(&u32le(1));
    stream.extend_from_slice(
        litchi_ole_common::property_set::SUMMARY_INFORMATION_FMTID.as_bytes(),
    );
    stream.extend_from_slice(&u32le(48));
    stream.extend_from_slice(&section);

    let mut writer = litchi_cfb::writer::OleWriter::new();
    let name = litchi_ole_common::property_set::Binding::SummaryInformation.name();
    writer.create_stream(&[name.as_str()], &stream).unwrap();
    let mut file = std::io::Cursor::new(Vec::new());
    writer.write_to(&mut file).unwrap();
    let editor = litchi_ole_common::property_set::Edit::new(
        file.into_inner(),
        litchi_cfb::OleFileLimits::default(),
    )
    .unwrap();
    let properties =
        litchi_ole_common::property_set::SummaryProperties::from_editor(&editor).unwrap();
    assert!(!properties.tolerance_report().preserves_content());
    properties
}

/// Properties whose streams would not be written as read are left out and
/// recorded, not dropped silently; writable properties produce streams.
#[test]
fn unwritable_properties_are_recorded() {
    let mut findings = Vec::new();
    assert!(property_streams(Some(&lossy_properties()), &mut findings).is_none());
    assert_eq!(findings, [Finding::PropertiesNotWritten]);

    let mut findings = Vec::new();
    assert!(property_streams(None, &mut findings).is_none());
    assert_eq!(findings, [Finding::PropertiesNotWritten]);

    let mut findings = Vec::new();
    let mut properties = litchi_ole_common::property_set::SummaryProperties::new();
    properties.set("Title", "Budget").unwrap();
    assert!(property_streams(Some(&properties), &mut findings).is_some());
    assert!(findings.is_empty());

    let mut findings = Vec::new();
    let empty = litchi_ole_common::property_set::SummaryProperties::new();
    assert!(property_streams(Some(&empty), &mut findings).is_none());
    assert!(findings.is_empty());
}
