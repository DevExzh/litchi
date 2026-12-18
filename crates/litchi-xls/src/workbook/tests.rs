//! Focused tests for the layered XLS workbook owner.

use super::codec::pivot_cache_stream_paths;
use super::model::{OpenOptions, Reader};
use crate::number_format::Formatting;
use crate::records::Encoding;
use litchi_biff::Records;
use litchi_core::sheet::Cell;
use std::io::Cursor;
use std::sync::Arc;

#[cfg(test)]
mod defined_name_tests {
    use super::{OpenOptions, Reader};
    use crate::{BuiltInName, DefinedNameKind, NameScope};
    use std::fs::File;
    use std::path::{Path, PathBuf};

    fn poi_fixture(name: &str) -> PathBuf {
        Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/poi/test-data/spreadsheet")
            .join(name)
    }

    fn open(name: &str) -> Reader<File> {
        Reader::new(File::open(poi_fixture(name)).unwrap()).unwrap()
    }

    #[test]
    fn opens_poi_named_input_with_exact_names_and_ranges() {
        let workbook = open("namedinput.xls");
        assert_eq!(workbook.defined_names().len(), 2);
        let first = workbook.defined_name("namedrangename", Some(0)).unwrap();
        assert_eq!(first.name, "NamedRangeName");
        assert_eq!(first.scope, NameScope::Workbook);
        assert!(!first.hidden);
        assert!(first.formula.as_deref().unwrap().contains("$A$1:$D$10"));
        let second = workbook.defined_name("SECONDNAMEDRANGE", None).unwrap();
        assert!(second.formula.as_deref().unwrap().contains("$D$17:$G$27"));
    }

    #[test]
    fn recognizes_deleted_unicode_and_named_formula_fixtures() {
        let deleted = open("24207.xls");
        assert_eq!(deleted.defined_name("a", None).unwrap().name, "a");
        assert!(deleted.defined_name("b", None).unwrap().is_deleted());

        let unicode = open("unicodeNameRecord.xls");
        assert!(!unicode.defined_names().is_empty());

        for fixture in ["named-cell-test.xls", "named-cell-in-formula-test.xls"] {
            let workbook = open(fixture);
            assert!(!workbook.defined_names().is_empty());
        }
    }

    #[test]
    fn recognizes_poi_print_area() {
        let workbook = open("SimpleWithPrintArea.xls");
        let print_area = workbook.print_area(0).unwrap();
        assert_eq!(
            print_area.kind,
            DefinedNameKind::BuiltIn(BuiltInName::PrintArea)
        );
        assert!(print_area.formula.is_some());
    }

    #[test]
    fn lookup_prefers_last_local_name_then_last_global_name() {
        use crate::{DefinedName, DefinedNameKind};
        let mut workbook = open("namedinput.xls");
        let template = workbook.defined_names[0].clone();
        workbook.defined_names.extend([
            DefinedName {
                name: "Rate".to_string(),
                scope: NameScope::Workbook,
                ..template.clone()
            },
            DefinedName {
                name: "RATE".to_string(),
                scope: NameScope::Workbook,
                record_index: 20,
                ..template.clone()
            },
            DefinedName {
                name: "rate".to_string(),
                scope: NameScope::Worksheet(0),
                record_index: 21,
                kind: DefinedNameKind::User,
                ..template
            },
        ]);
        assert_eq!(
            workbook.defined_name("RaTe", None).unwrap().record_index,
            20
        );
        assert_eq!(
            workbook.defined_name("RaTe", Some(0)).unwrap().record_index,
            21
        );
        assert_eq!(
            workbook.defined_name("RaTe", Some(1)).unwrap().record_index,
            20
        );
    }

    #[test]
    fn parses_names_after_xor_decryption() {
        let file = File::open(poi_fixture("xor-encryption-abc.xls")).unwrap();
        let workbook = Reader::new_with_options(file, OpenOptions::new().password("abc")).unwrap();
        assert!(workbook.defined_names().len() <= usize::from(u16::MAX));
    }

    #[test]
    fn a_password_required_open_hands_the_parsed_container_back() {
        let ole = litchi_cfb::OleFile::open(
            File::open(poi_fixture("xor-encryption-abc.xls")).unwrap(),
            litchi_cfb::OleFileLimits::default(),
        )
        .unwrap();
        let ole = match Reader::from_ole_file_or_password_required(ole, OpenOptions::new()) {
            Ok(Err(ole)) => ole,
            Ok(Ok(_)) => panic!("an encrypted workbook opened without a password"),
            Err(error) => panic!("expected the container back, got {error}"),
        };
        let workbook =
            Reader::from_ole_file_or_password_required(ole, OpenOptions::new().password("abc"))
                .unwrap()
                .unwrap_or_else(|_| panic!("the returned container opens with its password"));
        assert!(litchi_core::sheet::WorkbookTrait::worksheet_count(&workbook) > 0);
    }
}

fn push_record(stream: &mut Vec<u8>, record_type: u16, data: &[u8]) {
    stream.extend_from_slice(&record_type.to_le_bytes());
    stream.extend_from_slice(&(data.len() as u16).to_le_bytes());
    stream.extend_from_slice(data);
}

fn dval_data(rule_count: u32) -> Vec<u8> {
    let mut data = vec![0; 10];
    data.extend_from_slice(&(-1i32).to_le_bytes());
    data.extend_from_slice(&rule_count.to_le_bytes());
    data
}

fn dimensions_data(first_row: u32, last_row: u32, first_col: u16, last_col: u16) -> Vec<u8> {
    let mut data = Vec::new();
    data.extend_from_slice(&first_row.to_le_bytes());
    data.extend_from_slice(&last_row.to_le_bytes());
    data.extend_from_slice(&first_col.to_le_bytes());
    data.extend_from_slice(&last_col.to_le_bytes());
    data.extend_from_slice(&0u16.to_le_bytes());
    data
}

fn string_formula_data(row: u16, col: u16) -> Vec<u8> {
    let mut data = formula_data(row, col, &[]);
    data[6] = 0;
    data
}

fn string_formula_data_with_tokens(row: u16, col: u16, tokens: &[u8]) -> Vec<u8> {
    let mut data = formula_data(row, col, tokens);
    data[6] = 0;
    data
}

fn formula_data(row: u16, col: u16, tokens: &[u8]) -> Vec<u8> {
    let mut data = Vec::new();
    data.extend_from_slice(&row.to_le_bytes());
    data.extend_from_slice(&col.to_le_bytes());
    data.extend_from_slice(&0u16.to_le_bytes());
    data.extend_from_slice(&[3, 0, 0, 0, 0, 0, 0xFF, 0xFF]);
    data.extend_from_slice(&0u16.to_le_bytes());
    data.extend_from_slice(&0u32.to_le_bytes());
    data.extend_from_slice(&(tokens.len() as u16).to_le_bytes());
    data.extend_from_slice(tokens);
    data
}

fn array_data(first_row: u16, last_row: u16, first_col: u8, last_col: u8) -> Vec<u8> {
    let tokens = [0x1e, 7, 0];
    let mut data = Vec::new();
    data.extend_from_slice(&first_row.to_le_bytes());
    data.extend_from_slice(&last_row.to_le_bytes());
    data.extend_from_slice(&[first_col, last_col]);
    data.extend_from_slice(&0u16.to_le_bytes());
    data.extend_from_slice(&0u32.to_le_bytes());
    data.extend_from_slice(&(tokens.len() as u16).to_le_bytes());
    data.extend_from_slice(&tokens);
    data
}

#[test]
fn pivot_cache_stream_paths_are_sorted_without_unchecked_reparsing() {
    let paths = pivot_cache_stream_paths(vec![
        vec!["_SX_DB_CUR".into(), "0002".into()],
        vec!["_sx_db_cur".into(), "0001".into()],
        vec!["_SX_DB_CUR".into(), "not-hex".into()],
        vec!["_SX_DB_CUR".into()],
        vec!["Other".into(), "0003".into()],
    ]);

    assert_eq!(
        paths
            .iter()
            .map(|(stream_id, _)| *stream_id)
            .collect::<Vec<_>>(),
        vec![1, 2]
    );
    assert_eq!(paths[0].1[1], "0001");
    assert_eq!(paths[1].1[1], "0002");
}

#[test]
fn worksheet_expands_packed_numeric_and_blank_cells() {
    let mut mul_rk = Vec::new();
    mul_rk.extend_from_slice(&2u16.to_le_bytes());
    mul_rk.extend_from_slice(&4u16.to_le_bytes());
    mul_rk.extend_from_slice(&0u16.to_le_bytes());
    mul_rk.extend_from_slice(&((7u32 << 2) | 0x02).to_le_bytes());
    mul_rk.extend_from_slice(&1u16.to_le_bytes());
    mul_rk.extend_from_slice(&((250u32 << 2) | 0x03).to_le_bytes());
    mul_rk.extend_from_slice(&5u16.to_le_bytes());

    let mut mul_blank = Vec::new();
    mul_blank.extend_from_slice(&3u16.to_le_bytes());
    mul_blank.extend_from_slice(&1u16.to_le_bytes());
    mul_blank.extend_from_slice(&2u16.to_le_bytes());
    mul_blank.extend_from_slice(&3u16.to_le_bytes());
    mul_blank.extend_from_slice(&2u16.to_le_bytes());

    let mut stream = Vec::new();
    push_record(&mut stream, 0x00BD, &mul_rk);
    push_record(&mut stream, 0x00BE, &mul_blank);
    push_record(&mut stream, 0x000A, &[]);
    let mut records =
        Records::new(&stream, litchi_biff::Limits::default()).expect("valid BIFF limits");

    let worksheet = Reader::<Cursor<Vec<u8>>>::parse_worksheet_records(
        &mut records,
        stream.len() as u64,
        0,
        0,
        &Encoding::Utf16Le,
        "Sheet1",
        Arc::new(Vec::new()),
        Arc::new(Vec::new()),
        None,
        Arc::new(Formatting::default()),
    )
    .unwrap();

    assert!(matches!(
        worksheet.get_cell(2, 4).unwrap().value(),
        litchi_core::sheet::CellValue::Float(value) if *value == 7.0
    ));
    assert!(matches!(
        worksheet.get_cell(2, 5).unwrap().value(),
        litchi_core::sheet::CellValue::Float(value) if *value == 2.5
    ));
    assert!(worksheet.get_cell(3, 1).unwrap().is_empty());
    assert!(worksheet.get_cell(3, 2).unwrap().is_empty());
}

fn parse_cell_stream(stream: &[u8]) -> crate::Result<crate::Worksheet> {
    let mut records = Records::new(stream, litchi_biff::Limits::default()).unwrap();
    Reader::<Cursor<Vec<u8>>>::parse_worksheet_records(
        &mut records,
        stream.len() as u64,
        0,
        0,
        &Encoding::Utf16Le,
        "Sheet1",
        Arc::new(vec!["shared".into()]),
        Arc::new(Vec::new()),
        None,
        Arc::new(Formatting::default()),
    )
}

#[test]
fn fixed_cells_keep_values_and_formats_when_replacing_formulas() {
    use litchi_core::sheet::CellValue;

    let mut stream = Vec::new();
    for column in 0..5 {
        push_record(&mut stream, 0x0006, &formula_data(4, column, &[0x1e, 7, 0]));
    }
    push_record(&mut stream, 0x0201, &[4, 0, 0, 0, 1, 0]);
    let mut number = vec![4, 0, 1, 0, 2, 0];
    number.extend_from_slice(&(-3.5_f64).to_le_bytes());
    push_record(&mut stream, 0x0203, &number);
    push_record(&mut stream, 0x0205, &[4, 0, 2, 0, 3, 0, 7, 1]);
    let mut rk = vec![4, 0, 3, 0, 4, 0];
    rk.extend_from_slice(&((250_u32 << 2) | 3).to_le_bytes());
    push_record(&mut stream, 0x027e, &rk);
    push_record(&mut stream, 0x00fd, &[4, 0, 4, 0, 5, 0, 0, 0, 0, 0]);
    push_record(&mut stream, 0x000a, &[]);

    let sheet = parse_cell_stream(&stream).unwrap();
    let expected = [
        CellValue::Empty,
        CellValue::Float(-3.5),
        CellValue::Error("#DIV/0!".into()),
        CellValue::Float(2.5),
        CellValue::String("shared".into()),
    ];
    for (column, value) in (0_u16..).zip(expected) {
        let cell = sheet.get_cell(4, u32::from(column)).unwrap();
        assert_eq!(cell.value(), &value);
        assert_eq!(cell.xf_index(), column + 1);
        assert!(!cell.is_formula());
        assert_eq!(cell.shared_string_index(), (column == 4).then_some(0));
    }
}

#[test]
fn pending_formula_error_precedes_a_short_fixed_cell() {
    for (kind, length) in [
        (0x0201, 6),
        (0x0203, 14),
        (0x0205, 8),
        (0x027e, 10),
        (0x00fd, 10),
    ] {
        let mut short = Vec::new();
        push_record(&mut short, kind, &[0; 14][..length - 1]);
        push_record(&mut short, 0x000a, &[]);
        assert!(matches!(
            parse_cell_stream(&short),
            Err(crate::Error::InvalidLength { expected, found })
                if expected == length && found == length - 1
        ));

        let mut stream = Vec::new();
        push_record(&mut stream, 0x0006, &string_formula_data(0, 0));
        stream.extend_from_slice(&short);
        assert!(matches!(
            parse_cell_stream(&stream),
            Err(crate::Error::InvalidRecord { record_type, message })
                if record_type == kind && message.contains("String-valued Formula")
        ));
    }
}

#[test]
fn worksheet_resolves_formula_value_from_following_string_record() {
    let mut string_data = Vec::new();
    string_data.extend_from_slice(&3u16.to_le_bytes());
    string_data.push(1);
    for code_unit in "文😀".encode_utf16() {
        string_data.extend_from_slice(&code_unit.to_le_bytes());
    }

    let mut stream = Vec::new();
    push_record(&mut stream, 0x0006, &string_formula_data(4, 5));
    push_record(&mut stream, 0x0207, &string_data);
    push_record(&mut stream, 0x000A, &[]);
    let mut records =
        Records::new(&stream, litchi_biff::Limits::default()).expect("valid BIFF limits");

    let worksheet = Reader::<Cursor<Vec<u8>>>::parse_worksheet_records(
        &mut records,
        stream.len() as u64,
        0,
        0,
        &Encoding::Utf16Le,
        "Sheet1",
        Arc::new(Vec::new()),
        Arc::new(Vec::new()),
        None,
        Arc::new(Formatting::default()),
    )
    .unwrap();
    let cell = worksheet.get_cell(4, 5).unwrap();

    assert!(cell.is_formula());
    assert!(matches!(
        cell.value(),
        litchi_core::sheet::CellValue::String(value) if value == "文😀"
    ));
}

/// Several orphan `PtgExp` formulas are refused by naming the lowest
/// position, on every parse: the choice must not follow hash iteration order.
#[test]
fn worksheet_refuses_several_orphan_ptg_exp_formulas_deterministically() {
    fn orphan(row: u16, column: u16) -> Vec<u8> {
        let mut payload = Vec::new();
        payload.extend_from_slice(&row.to_le_bytes());
        payload.extend_from_slice(&column.to_le_bytes());
        payload.extend_from_slice(&0u16.to_le_bytes());
        payload.extend_from_slice(&1.5_f64.to_le_bytes());
        payload.extend_from_slice(&0u16.to_le_bytes());
        payload.extend_from_slice(&0u32.to_le_bytes());
        payload.extend_from_slice(&5u16.to_le_bytes());
        payload.push(0x01);
        payload.extend_from_slice(&row.to_le_bytes());
        payload.extend_from_slice(&column.to_le_bytes());
        payload
    }
    let mut stream = Vec::new();
    for (row, column) in [(40, 1), (7, 3), (7, 2), (12, 0), (90, 9)] {
        push_record(&mut stream, 0x0006, &orphan(row, column));
    }
    push_record(&mut stream, 0x000A, &[]);
    for _ in 0..32 {
        let mut records =
            Records::new(&stream, litchi_biff::Limits::default()).expect("valid BIFF limits");
        let error = Reader::<Cursor<Vec<u8>>>::parse_worksheet_records(
            &mut records,
            stream.len() as u64,
            0,
            0,
            &Encoding::Utf16Le,
            "Sheet1",
            Arc::new(Vec::new()),
            Arc::new(Vec::new()),
            None,
            Arc::new(Formatting::default()),
        )
        .unwrap_err();
        assert_eq!(
            error.to_string(),
            "Invalid record 0x0006: Formula at (7, 2) contains an orphan PtgExp"
        );
    }
}

#[test]
fn worksheet_rejects_formula_missing_its_string_record() {
    let mut stream = Vec::new();
    push_record(&mut stream, 0x0006, &string_formula_data(0, 0));
    push_record(&mut stream, 0x000A, &[]);
    let mut records =
        Records::new(&stream, litchi_biff::Limits::default()).expect("valid BIFF limits");

    let result = Reader::<Cursor<Vec<u8>>>::parse_worksheet_records(
        &mut records,
        stream.len() as u64,
        0,
        0,
        &Encoding::Utf16Le,
        "Sheet1",
        Arc::new(Vec::new()),
        Arc::new(Vec::new()),
        None,
        Arc::new(Formatting::default()),
    );

    assert!(result.is_err());
}

#[test]
fn custom_view_closing_record_restores_primary_page_setup_collection() {
    let mut custom_view_begin = vec![0; 64];
    custom_view_begin[20..24].copy_from_slice(&100u32.to_le_bytes());

    let mut stream = Vec::new();
    push_record(
        &mut stream,
        crate::custom_view::USER_S_VIEW_BEGIN_RECORD_TYPE,
        &custom_view_begin,
    );
    // Custom-view content is consumed inertly by the worksheet parser.
    push_record(&mut stream, 0x0014, &[]);
    push_record(
        &mut stream,
        crate::custom_view::USER_S_VIEW_END_RECORD_TYPE,
        &1u16.to_le_bytes(),
    );
    // This record belongs to the worksheet's primary page-setup block.
    push_record(&mut stream, 0x0014, &[]);
    push_record(&mut stream, 0x000A, &[]);

    let mut records =
        Records::new(&stream, litchi_biff::Limits::default()).expect("valid BIFF limits");
    let worksheet = Reader::<Cursor<Vec<u8>>>::parse_worksheet_records(
        &mut records,
        stream.len() as u64,
        0,
        0,
        &Encoding::Utf16Le,
        "Sheet1",
        Arc::new(Vec::new()),
        Arc::new(Vec::new()),
        None,
        Arc::new(Formatting::default()),
    )
    .unwrap();

    assert!(worksheet.page_setup().is_some());
}

#[test]
fn worksheet_resolves_string_formula_across_intervening_array_record() {
    // MS-XLS 2.1: FORMULA = Formula [Array / Table / ShrFmla / SUB]
    // [String *Continue], so an Array record may sit between the Formula
    // and its cached String result.
    let mut array = Vec::new();
    array.extend_from_slice(&4u16.to_le_bytes()); // rwFirst
    array.extend_from_slice(&4u16.to_le_bytes()); // rwLast
    array.push(5); // colFirst
    array.push(5); // colLast
    array.extend_from_slice(&[0; 6]); // reserved/options
    array.extend_from_slice(&3u16.to_le_bytes()); // cce
    array.extend_from_slice(&[0x1E, 0x01, 0x00]); // PtgInt 1

    let mut string_data = Vec::new();
    string_data.extend_from_slice(&5u16.to_le_bytes());
    string_data.push(0);
    string_data.extend_from_slice(b"array");

    let mut stream = Vec::new();
    push_record(&mut stream, 0x0200, &dimensions_data(4, 5, 5, 6));
    let anchor = [0x01, 4, 0, 5, 0];
    push_record(
        &mut stream,
        0x0006,
        &string_formula_data_with_tokens(4, 5, &anchor),
    );
    push_record(&mut stream, 0x0221, &array);
    push_record(&mut stream, 0x0207, &string_data);
    push_record(&mut stream, 0x000A, &[]);
    let mut records =
        Records::new(&stream, litchi_biff::Limits::default()).expect("valid BIFF limits");

    let worksheet = Reader::<Cursor<Vec<u8>>>::parse_worksheet_records(
        &mut records,
        stream.len() as u64,
        0,
        0,
        &Encoding::Utf16Le,
        "Sheet1",
        Arc::new(Vec::new()),
        Arc::new(Vec::new()),
        None,
        Arc::new(Formatting::default()),
    )
    .unwrap();
    let cell = worksheet.get_cell(4, 5).unwrap();

    assert!(cell.is_formula());
    assert!(matches!(
        cell.value(),
        litchi_core::sheet::CellValue::String(value) if value == "array"
    ));
    assert!(cell.is_array_formula());
    assert_eq!(worksheet.array_formulas().len(), 1);
}

#[test]
fn worksheet_resolves_string_formula_spanning_continue_records() {
    // The declared characters do not fit in the String record; the rest
    // arrive in a Continue record with its own option-flags byte.
    let mut string_data = Vec::new();
    string_data.extend_from_slice(&6u16.to_le_bytes());
    string_data.push(0);
    string_data.extend_from_slice(b"abc");

    let mut continues = Vec::new();
    continues.push(0); // fHighByte = 0 for this chunk
    continues.extend_from_slice(b"def");

    let mut stream = Vec::new();
    push_record(&mut stream, 0x0006, &string_formula_data(1, 2));
    push_record(&mut stream, 0x0207, &string_data);
    push_record(&mut stream, 0x003C, &continues);
    push_record(&mut stream, 0x000A, &[]);
    let mut records =
        Records::new(&stream, litchi_biff::Limits::default()).expect("valid BIFF limits");

    let worksheet = Reader::<Cursor<Vec<u8>>>::parse_worksheet_records(
        &mut records,
        stream.len() as u64,
        0,
        0,
        &Encoding::Utf16Le,
        "Sheet1",
        Arc::new(Vec::new()),
        Arc::new(Vec::new()),
        None,
        Arc::new(Formatting::default()),
    )
    .unwrap();
    let cell = worksheet.get_cell(1, 2).unwrap();

    assert!(cell.is_formula());
    assert!(matches!(
        cell.value(),
        litchi_core::sheet::CellValue::String(value) if value == "abcdef"
    ));
}

#[test]
fn worksheet_enforces_dval_dv_ordering() {
    let mut stream = Vec::new();
    push_record(
        &mut stream,
        super::super::data_validation::DVAL_RECORD_TYPE,
        &dval_data(0),
    );
    push_record(&mut stream, 0x000A, &[]);
    let mut records =
        Records::new(&stream, litchi_biff::Limits::default()).expect("valid BIFF limits");
    let worksheet = Reader::<Cursor<Vec<u8>>>::parse_worksheet_records(
        &mut records,
        stream.len() as u64,
        0,
        0,
        &Encoding::Utf16Le,
        "Sheet1",
        Arc::new(Vec::new()),
        Arc::new(Vec::new()),
        None,
        Arc::new(Formatting::default()),
    )
    .unwrap();
    assert_eq!(
        worksheet
            .data_validation_settings()
            .unwrap()
            .declared_rule_count(),
        0
    );
    assert!(worksheet.data_validations().is_empty());

    let mut stream = Vec::new();
    push_record(
        &mut stream,
        super::super::data_validation::DVAL_RECORD_TYPE,
        &dval_data(1),
    );
    push_record(&mut stream, 0x000A, &[]);
    let mut records =
        Records::new(&stream, litchi_biff::Limits::default()).expect("valid BIFF limits");
    assert!(
        Reader::<Cursor<Vec<u8>>>::parse_worksheet_records(
            &mut records,
            stream.len() as u64,
            0,
            0,
            &Encoding::Utf16Le,
            "Sheet1",
            Arc::new(Vec::new()),
            Arc::new(Vec::new()),
            None,
            Arc::new(Formatting::default()),
        )
        .is_err()
    );
}

#[test]
fn reads_data_validation_fixtures() {
    let root = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("../..");
    let empty = Reader::new(
        std::fs::File::open(root.join("test-data/poi/test-data/spreadsheet/dvEmpty.xls")).unwrap(),
    )
    .unwrap();
    let sheet = empty.xls_worksheet(0).unwrap();
    assert_eq!(
        sheet
            .data_validation_settings()
            .unwrap()
            .declared_rule_count(),
        0
    );
    assert!(sheet.data_validations().is_empty());

    let validation = Reader::new(
        std::fs::File::open(
            root.join("test-data/libreoffice-core/sc/qa/unit/data/xls/validation.xls"),
        )
        .unwrap(),
    )
    .unwrap();
    let sheet = validation.xls_worksheet(0).unwrap();
    assert!(!sheet.data_validations().is_empty());
    for rule in sheet.data_validations() {
        assert!(
            rule.formula1().is_some()
                || rule.kind() == super::super::data_validation::DataValidationKind::Any
        );
        assert!(!rule.ranges().is_empty());
    }
    assert!(
        sheet
            .data_validations()
            .iter()
            .flat_map(|rule| rule.ranges())
            .any(|range| {
                range.first_row() <= 4
                    && range.last_row() >= 4
                    && range.first_column() <= 3
                    && range.last_column() >= 3
            })
    );
    assert!(
        sheet
            .data_validations()
            .iter()
            .flat_map(|rule| rule.ranges())
            .any(|range| {
                range.first_row() <= 8
                    && range.last_row() >= 8
                    && range.first_column() <= 5
                    && range.last_column() >= 5
            })
    );
}

#[test]
fn worksheet_rejects_malformed_optional_validation_records_and_continue() {
    for stream in [
        {
            let mut stream = Vec::new();
            push_record(
                &mut stream,
                super::super::data_validation::DVAL_RECORD_TYPE,
                &[0; 17],
            );
            push_record(&mut stream, 0x000A, &[]);
            stream
        },
        {
            let mut stream = Vec::new();
            push_record(
                &mut stream,
                super::super::data_validation::DVAL_RECORD_TYPE,
                &dval_data(1),
            );
            push_record(
                &mut stream,
                super::super::data_validation::DV_RECORD_TYPE,
                &[],
            );
            push_record(&mut stream, 0x000A, &[]);
            stream
        },
        {
            let mut stream = Vec::new();
            push_record(
                &mut stream,
                super::super::data_validation::DVAL_RECORD_TYPE,
                &dval_data(1),
            );
            push_record(&mut stream, 0x003C, &[0]);
            push_record(&mut stream, 0x000A, &[]);
            stream
        },
    ] {
        let mut records =
            Records::new(&stream, litchi_biff::Limits::default()).expect("valid BIFF limits");
        assert!(
            Reader::<Cursor<Vec<u8>>>::parse_worksheet_records(
                &mut records,
                stream.len() as u64,
                0,
                0,
                &Encoding::Utf16Le,
                "Sheet1",
                Arc::new(Vec::new()),
                Arc::new(Vec::new()),
                None,
                Arc::new(Formatting::default()),
            )
            .is_err()
        );
    }
}

#[test]
fn worksheet_expands_shared_formula_relative_references() {
    let anchor = [0x01, 0, 0, 1, 0];
    let template = [
        0x4c, 0, 0, 0xff, 0xc0, // same row, previous column
        0x1e, 2, 0, 0x05, // * 2
    ];
    let mut shared = Vec::new();
    shared.extend_from_slice(&0u16.to_le_bytes());
    shared.extend_from_slice(&1u16.to_le_bytes());
    shared.extend_from_slice(&[1, 1, 0, 2]); // columns, reserved, cUse
    shared.extend_from_slice(&(template.len() as u16).to_le_bytes());
    shared.extend_from_slice(&template);

    let mut stream = Vec::new();
    let mut owner_formula = formula_data(0, 1, &anchor);
    owner_formula[14..16].copy_from_slice(&0x0008u16.to_le_bytes());
    push_record(&mut stream, 0x0006, &owner_formula);
    push_record(&mut stream, 0x04bc, &shared);
    let mut participant_formula = formula_data(1, 1, &anchor);
    participant_formula[14..16].copy_from_slice(&0x0008u16.to_le_bytes());
    push_record(&mut stream, 0x0006, &participant_formula);
    push_record(&mut stream, 0x000a, &[]);
    let mut records =
        Records::new(&stream, litchi_biff::Limits::default()).expect("valid BIFF limits");
    let worksheet = Reader::<Cursor<Vec<u8>>>::parse_worksheet_records(
        &mut records,
        stream.len() as u64,
        0,
        0,
        &Encoding::Utf16Le,
        "Sheet1",
        Arc::new(Vec::new()),
        Arc::new(Vec::new()),
        None,
        Arc::new(Formatting::default()),
    )
    .unwrap();

    let first = worksheet.get_cell(0, 1).unwrap();
    let second = worksheet.get_cell(1, 1).unwrap();
    assert_eq!(first.formula(), Some("=(A1*2)"));
    assert_eq!(second.formula(), Some("=(A2*2)"));
    assert_eq!(first.formula_bytes(), Some(anchor.as_slice()));
    assert_eq!(second.formula_bytes(), Some(anchor.as_slice()));
}

#[test]
fn worksheet_resolves_array_formula_for_every_cell() {
    let anchor = [0x01, 0, 0, 2, 0];
    let template = [0x1e, 7, 0];
    let mut array = Vec::new();
    array.extend_from_slice(&0u16.to_le_bytes());
    array.extend_from_slice(&1u16.to_le_bytes());
    array.extend_from_slice(&[2, 2]);
    array.extend_from_slice(&0u16.to_le_bytes());
    array.extend_from_slice(&0u32.to_le_bytes());
    array.extend_from_slice(&(template.len() as u16).to_le_bytes());
    array.extend_from_slice(&template);

    let mut stream = Vec::new();
    push_record(&mut stream, 0x0200, &dimensions_data(0, 2, 2, 3));
    push_record(&mut stream, 0x0006, &formula_data(0, 2, &anchor));
    push_record(&mut stream, 0x0221, &array);
    push_record(&mut stream, 0x0006, &formula_data(1, 2, &anchor));
    push_record(&mut stream, 0x000a, &[]);
    let mut records =
        Records::new(&stream, litchi_biff::Limits::default()).expect("valid BIFF limits");
    let worksheet = Reader::<Cursor<Vec<u8>>>::parse_worksheet_records(
        &mut records,
        stream.len() as u64,
        0,
        0,
        &Encoding::Utf16Le,
        "Sheet1",
        Arc::new(Vec::new()),
        Arc::new(Vec::new()),
        None,
        Arc::new(Formatting::default()),
    )
    .unwrap();

    assert_eq!(worksheet.get_cell(0, 2).unwrap().formula(), Some("=7"));
    assert_eq!(worksheet.get_cell(1, 2).unwrap().formula(), Some("=7"));
    assert!(worksheet.get_cell(0, 2).unwrap().is_array_formula());
    assert!(worksheet.get_cell(1, 2).unwrap().is_array_formula());
    assert!(worksheet.array_formula_at(1, 2).is_some());
    assert_eq!(worksheet.array_formulas().len(), 1);
    let first = worksheet.get_cell(0, 2).unwrap();
    let second = worksheet.get_cell(1, 2).unwrap();
    let owner = worksheet.array_formulas().next().unwrap();
    assert!(std::ptr::eq(
        first.formula().unwrap(),
        second.formula().unwrap()
    ));
    assert!(std::ptr::eq(first.array_formula().unwrap(), owner));
    assert!(std::ptr::eq(second.array_formula().unwrap(), owner));
    assert!(std::ptr::eq(
        first.formula_metadata().unwrap().array_owner().unwrap(),
        owner,
    ));
}

#[test]
fn worksheet_rejects_orphan_and_incomplete_array_ptg_exp_links() {
    let anchor = [0x01, 0, 0, 2, 0];
    let orphan = {
        let mut stream = Vec::new();
        push_record(&mut stream, 0x0200, &dimensions_data(0, 2, 2, 3));
        push_record(&mut stream, 0x0006, &formula_data(0, 2, &anchor));
        push_record(&mut stream, 0x000a, &[]);
        stream
    };

    let incomplete = {
        let template = [0x1e, 7, 0];
        let mut array = Vec::new();
        array.extend_from_slice(&0u16.to_le_bytes());
        array.extend_from_slice(&1u16.to_le_bytes());
        array.extend_from_slice(&[2, 2]);
        array.extend_from_slice(&0u16.to_le_bytes());
        array.extend_from_slice(&0u32.to_le_bytes());
        array.extend_from_slice(&(template.len() as u16).to_le_bytes());
        array.extend_from_slice(&template);
        let mut stream = Vec::new();
        push_record(&mut stream, 0x0006, &formula_data(0, 2, &anchor));
        push_record(&mut stream, 0x0221, &array);
        push_record(&mut stream, 0x000a, &[]);
        stream
    };

    for stream in [orphan, incomplete] {
        let mut records =
            Records::new(&stream, litchi_biff::Limits::default()).expect("valid BIFF limits");
        assert!(
            Reader::<Cursor<Vec<u8>>>::parse_worksheet_records(
                &mut records,
                stream.len() as u64,
                0,
                0,
                &Encoding::Utf16Le,
                "Sheet1",
                Arc::new(Vec::new()),
                Arc::new(Vec::new()),
                None,
                Arc::new(Formatting::default()),
            )
            .is_err()
        );
    }
}

#[test]
fn worksheet_rejects_array_without_dimensions_and_second_formula_companion() {
    let anchor = [0x01, 0, 0, 2, 0];
    let template = [0x1e, 7, 0];
    let mut array = Vec::new();
    array.extend_from_slice(&0u16.to_le_bytes());
    array.extend_from_slice(&0u16.to_le_bytes());
    array.extend_from_slice(&[2, 2]);
    array.extend_from_slice(&0u16.to_le_bytes());
    array.extend_from_slice(&0u32.to_le_bytes());
    array.extend_from_slice(&(template.len() as u16).to_le_bytes());
    array.extend_from_slice(&template);

    let without_dimensions = {
        let mut stream = Vec::new();
        push_record(&mut stream, 0x0006, &formula_data(0, 2, &anchor));
        push_record(&mut stream, 0x0221, &array);
        push_record(&mut stream, 0x000a, &[]);
        stream
    };

    let with_second_companion = {
        let mut shared = Vec::new();
        shared.extend_from_slice(&0u16.to_le_bytes());
        shared.extend_from_slice(&0u16.to_le_bytes());
        shared.extend_from_slice(&[2, 2, 0, 1]);
        shared.extend_from_slice(&(template.len() as u16).to_le_bytes());
        shared.extend_from_slice(&template);
        let mut stream = Vec::new();
        push_record(&mut stream, 0x0200, &dimensions_data(0, 1, 2, 3));
        push_record(&mut stream, 0x0006, &formula_data(0, 2, &anchor));
        push_record(&mut stream, 0x0221, &array);
        push_record(&mut stream, 0x04bc, &shared);
        push_record(&mut stream, 0x000a, &[]);
        stream
    };

    let cross_kind_same_anchor = {
        let mut stream = Vec::new();
        push_record(&mut stream, 0x0200, &dimensions_data(0, 1, 2, 3));
        push_record(&mut stream, 0x0006, &formula_data(0, 2, &anchor));
        push_record(&mut stream, 0x0221, &array);
        push_record(&mut stream, 0x0006, &formula_data(0, 2, &anchor));
        push_record(&mut stream, 0x0091, &[]);
        push_record(&mut stream, 0x000a, &[]);
        stream
    };

    for stream in [
        without_dimensions,
        with_second_companion,
        cross_kind_same_anchor,
    ] {
        let mut records =
            Records::new(&stream, litchi_biff::Limits::default()).expect("valid BIFF limits");
        assert!(
            Reader::<Cursor<Vec<u8>>>::parse_worksheet_records(
                &mut records,
                stream.len() as u64,
                0,
                0,
                &Encoding::Utf16Le,
                "Sheet1",
                Arc::new(Vec::new()),
                Arc::new(Vec::new()),
                None,
                Arc::new(Formatting::default()),
            )
            .is_err()
        );
    }
}

#[test]
fn worksheet_rejects_formula_companions_without_an_adjacent_formula() {
    for record_type in [0x0221, crate::data_table::TABLE_RECORD_TYPE, 0x04bc, 0x0091] {
        let mut stream = Vec::new();
        push_record(&mut stream, record_type, &[]);
        push_record(&mut stream, 0x000a, &[]);
        let mut records =
            Records::new(&stream, litchi_biff::Limits::default()).expect("valid BIFF limits");
        assert!(
            Reader::<Cursor<Vec<u8>>>::parse_worksheet_records(
                &mut records,
                stream.len() as u64,
                0,
                0,
                &Encoding::Utf16Le,
                "Sheet1",
                Arc::new(Vec::new()),
                Arc::new(Vec::new()),
                None,
                Arc::new(Formatting::default()),
            )
            .is_err()
        );
    }
}

#[test]
fn worksheet_indexes_many_array_ranges_and_rejects_indexed_overlap() {
    let mut nonoverlap = Vec::new();
    push_record(&mut nonoverlap, 0x0200, &dimensions_data(0, 64, 0, 8));
    for row in 0u16..64 {
        for col in 0u8..8 {
            let row_bytes = row.to_le_bytes();
            let anchor = [0x01, row_bytes[0], row_bytes[1], col, 0];
            push_record(
                &mut nonoverlap,
                0x0006,
                &formula_data(row, u16::from(col), &anchor),
            );
            push_record(&mut nonoverlap, 0x0221, &array_data(row, row, col, col));
        }
    }
    push_record(&mut nonoverlap, 0x000a, &[]);
    let mut records =
        Records::new(&nonoverlap, litchi_biff::Limits::default()).expect("valid BIFF limits");
    let worksheet = Reader::<Cursor<Vec<u8>>>::parse_worksheet_records(
        &mut records,
        nonoverlap.len() as u64,
        0,
        0,
        &Encoding::Utf16Le,
        "Sheet1",
        Arc::new(Vec::new()),
        Arc::new(Vec::new()),
        None,
        Arc::new(Formatting::default()),
    )
    .unwrap();
    assert_eq!(worksheet.array_formulas().len(), 512);

    let first_anchor = [0x01, 0, 0, 0, 0];
    let second_anchor = [0x01, 0, 0, 1, 0];
    let mut overlap = Vec::new();
    push_record(&mut overlap, 0x0200, &dimensions_data(0, 1, 0, 3));
    push_record(&mut overlap, 0x0006, &formula_data(0, 0, &first_anchor));
    push_record(&mut overlap, 0x0221, &array_data(0, 0, 0, 1));
    push_record(&mut overlap, 0x0006, &formula_data(0, 1, &first_anchor));
    push_record(&mut overlap, 0x0006, &formula_data(0, 1, &second_anchor));
    push_record(&mut overlap, 0x0221, &array_data(0, 0, 1, 2));
    push_record(&mut overlap, 0x000a, &[]);
    let mut records =
        Records::new(&overlap, litchi_biff::Limits::default()).expect("valid BIFF limits");
    assert!(
        Reader::<Cursor<Vec<u8>>>::parse_worksheet_records(
            &mut records,
            overlap.len() as u64,
            0,
            0,
            &Encoding::Utf16Le,
            "Sheet1",
            Arc::new(Vec::new()),
            Arc::new(Vec::new()),
            None,
            Arc::new(Formatting::default()),
        )
        .is_err()
    );
}

/// An embedded chart substream (BOF ... EOF after its drawing object) holds
/// chart-sheet records such as HEADER and its own EOF. The worksheet parser
/// must skip it: it once stopped at the chart's EOF, and the chart's HEADER
/// collided with the worksheet's, so the complete reader dropped the
/// worksheet.
#[test]
fn worksheet_skips_embedded_chart_substreams() {
    let mut number = Vec::new();
    number.extend_from_slice(&1u16.to_le_bytes());
    number.extend_from_slice(&0u16.to_le_bytes());
    number.extend_from_slice(&15u16.to_le_bytes());
    number.extend_from_slice(&4.5f64.to_le_bytes());
    let mut chart_bof = Vec::new();
    chart_bof.extend_from_slice(&0x0600u16.to_le_bytes());
    chart_bof.extend_from_slice(&0x0020u16.to_le_bytes());
    chart_bof.extend_from_slice(&[0; 12]);

    let mut stream = Vec::new();
    push_record(&mut stream, 0x0014, &[0, 0, 0]);
    push_record(&mut stream, 0x0809, &chart_bof);
    push_record(&mut stream, 0x0014, &[0, 0, 0]);
    push_record(&mut stream, 0x000A, &[]);
    push_record(&mut stream, 0x0203, &number);
    push_record(&mut stream, 0x000A, &[]);
    let mut records =
        Records::new(&stream, litchi_biff::Limits::default()).expect("valid BIFF limits");

    let worksheet = Reader::<Cursor<Vec<u8>>>::parse_worksheet_records(
        &mut records,
        stream.len() as u64,
        0,
        0,
        &Encoding::Utf16Le,
        "Sheet1",
        Arc::new(Vec::new()),
        Arc::new(Vec::new()),
        None,
        Arc::new(Formatting::default()),
    )
    .unwrap();
    assert!(matches!(
        worksheet.get_cell(1, 0).unwrap().value(),
        litchi_core::sheet::CellValue::Float(value) if *value == 4.5
    ));
    assert!(records.next().is_none());
}
