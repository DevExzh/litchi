#![allow(
    clippy::cast_possible_truncation,
    reason = "test fixture uses bounded literal casts, panic-on-failure extraction, exact floating sentinels, or explicit negative fallback solely to state its assertion"
)]

mod order;

use super::model::{AutoFilter, ColumnInfo, RowInfo};
use super::*;
use crate::builder::Builder;
use crate::comments::Record;
use crate::conditional_formatting::Formatting;
use crate::hyperlinks::Hyperlink;
use crate::merged_cells::MergedCell;
use crate::package::data_validation::Validation;
use crate::package::error::Error;
use crate::package::formula::{Group, GroupKind, ParsedFormula, Range};
use crate::package::web_extension_bindings::Binding;
use crate::raw::Records;
use crate::raw::{Encoder, kind};
use litchi_core::binary;
use litchi_core::sheet::CellValue;
use std::io::Cursor;

#[test]
fn test_set_and_get_cell() {
    let mut sheet = Worksheet::new("Sheet1");
    sheet.set_cell(0, 0, "Hello");
    sheet.set_cell(1, 1, 42.0);

    assert_eq!(sheet.get_cell(0, 0).and_then(|v| v.as_str()), Some("Hello"));
    assert_eq!(sheet.get_cell(1, 1).and_then(|v| v.as_float()), Some(42.0));
}

#[test]
fn writes_worksheet_web_extension_collection() {
    let formula = ParsedFormula {
        rgce: vec![0x3B, 0, 0, 0, 0, 0, 0, 3, 0, 0, 0, 0, 0, 1, 0],
        rgcb: Vec::new(),
    };
    let binding = Binding::new(
        "sales-table",
        formula,
        |index| index == 0,
        crate::raw::Limits::DEFAULT,
    )
    .unwrap();
    let mut sheet = Worksheet::new("Sheet1");
    sheet
        .set_web_extension_bindings(vec![binding.clone()])
        .unwrap();
    let mut buffer = Vec::new();
    let mut writer = Encoder::new(&mut buffer, crate::raw::Limits::DEFAULT);
    let mut shared_strings = crate::writer::SharedStringsWriter::new();
    sheet.write(&mut writer, &mut shared_strings).unwrap();

    let records = Records::new(&buffer, crate::raw::Limits::DEFAULT)
        .collect::<Result<Vec<_>, _>>()
        .unwrap();
    let begin = records
        .iter()
        .position(|record| record.kind() == kind::BEGIN_WEB_EXTENSIONS)
        .unwrap();
    assert_eq!(records[begin - 1].kind(), kind::FRT_BEGIN);
    assert_eq!(records[begin + 3].kind(), kind::FRT_END);
    assert!(records[begin].payload().is_empty());
    assert_eq!(records[begin + 1].kind(), kind::WEB_EXTENSION);
    assert_eq!(
        Binding::parse_payload(
            records[begin + 1].payload(),
            |index| index == 0,
            crate::raw::Limits::DEFAULT
        )
        .unwrap(),
        binding
    );
    assert_eq!(records[begin + 2].kind(), kind::END_WEB_EXTENSIONS);
    assert!(records[begin + 2].payload().is_empty());
}

#[test]
fn test_set_cell_with_style() {
    let mut sheet = Worksheet::new("Sheet1");
    sheet.set_cell_with_style(0, 0, "Styled", 5);

    assert_eq!(
        sheet.get_cell(0, 0).and_then(|v| v.as_str()),
        Some("Styled")
    );
    assert_eq!(sheet.cell_count(), 1);
}

#[test]
fn test_delete_cell() {
    let mut sheet = Worksheet::new("Sheet1");
    sheet.set_cell(0, 0, "Hello");

    assert!(sheet.delete_cell(0, 0).is_some());
    assert!(sheet.get_cell(0, 0).is_none());
}

#[test]
fn test_delete_row() {
    let mut sheet = Worksheet::new("Sheet1");
    sheet.set_cell(0, 0, "Row 0");
    sheet.set_cell(1, 0, "Row 1");
    sheet.set_cell(2, 0, "Row 2");

    sheet.delete_row(1);

    assert_eq!(sheet.get_cell(0, 0).and_then(|v| v.as_str()), Some("Row 0"));
    assert_eq!(sheet.get_cell(1, 0).and_then(|v| v.as_str()), Some("Row 2"));
    assert!(sheet.get_cell(2, 0).is_none());
}

#[test]
fn test_delete_column() {
    let mut sheet = Worksheet::new("Sheet1");
    sheet.set_cell(0, 0, "Col 0");
    sheet.set_cell(0, 1, "Col 1");
    sheet.set_cell(0, 2, "Col 2");

    sheet.delete_column(1);

    assert_eq!(sheet.get_cell(0, 0).and_then(|v| v.as_str()), Some("Col 0"));
    assert_eq!(sheet.get_cell(0, 1).and_then(|v| v.as_str()), Some("Col 2"));
    assert!(sheet.get_cell(0, 2).is_none());
}

#[test]
fn test_insert_row() {
    let mut sheet = Worksheet::new("Sheet1");
    sheet.set_cell(0, 0, "Row 0");
    sheet.set_cell(1, 0, "Row 1");

    sheet.insert_row(1);

    assert_eq!(sheet.get_cell(0, 0).and_then(|v| v.as_str()), Some("Row 0"));
    assert!(sheet.get_cell(1, 0).is_none()); // Inserted row is empty
    assert_eq!(sheet.get_cell(2, 0).and_then(|v| v.as_str()), Some("Row 1"));
}

#[test]
fn test_insert_column() {
    let mut sheet = Worksheet::new("Sheet1");
    sheet.set_cell(0, 0, "Col 0");
    sheet.set_cell(0, 1, "Col 1");

    sheet.insert_column(1);

    assert_eq!(sheet.get_cell(0, 0).and_then(|v| v.as_str()), Some("Col 0"));
    assert!(sheet.get_cell(0, 1).is_none()); // Inserted column is empty
    assert_eq!(sheet.get_cell(0, 2).and_then(|v| v.as_str()), Some("Col 1"));
}

#[test]
fn test_dimensions() {
    let mut sheet = Worksheet::new("Sheet1");
    assert!(sheet.dimensions().is_none());

    sheet.set_cell(5, 10, "Test");
    assert_eq!(sheet.dimensions(), Some((0, 0, 5, 10)));
}

#[test]
fn test_cell_count() {
    let mut sheet = Worksheet::new("Sheet1");
    assert_eq!(sheet.cell_count(), 0);

    sheet.set_cell(0, 0, "A");
    sheet.set_cell(0, 1, "B");
    sheet.set_cell(1, 0, "C");

    assert_eq!(sheet.cell_count(), 3);
}

#[test]
fn test_name() {
    let sheet = Worksheet::new("Sheet1");
    assert_eq!(sheet.name(), "Sheet1");
}

#[test]
fn test_set_name() {
    let mut sheet = Worksheet::new("Sheet1");
    sheet.set_name("RenamedSheet");
    assert_eq!(sheet.name(), "RenamedSheet");
}

#[test]
fn test_set_column_width() {
    let mut sheet = Worksheet::new("Sheet1");
    sheet.set_column_width(0, 15.5);
    sheet.set_column_width(2, 20.0);

    // Verify columns are set
    assert_eq!(sheet.columns.len(), 2);
}

#[test]
fn test_set_row_height() {
    let mut sheet = Worksheet::new("Sheet1");
    sheet.set_row_height(0, 25.0);
    sheet.set_row_height(3, 30.5);

    // Verify rows are set
    assert_eq!(sheet.rows.len(), 2);
}

#[test]
fn test_clear() {
    let mut sheet = Worksheet::new("Sheet1");
    sheet.set_cell(0, 0, "Test");
    sheet.add_merged_cell(MergedCell::new(0, 1, 0, 1));

    sheet.clear();

    assert_eq!(sheet.cell_count(), 0);
    assert!(sheet.merged_cells.is_empty());
    assert!(sheet.dimensions().is_none());
}

#[test]
fn test_add_merged_cell() {
    let mut sheet = Worksheet::new("Sheet1");
    let merged = MergedCell::new(0, 1, 0, 1);
    sheet.add_merged_cell(merged);

    assert_eq!(sheet.merged_cells().len(), 1);
    assert_eq!(sheet.merged_cells()[0].row_first, 0);
    assert_eq!(sheet.merged_cells()[0].row_last, 1);
}

#[test]
fn test_add_hyperlink() {
    let mut sheet = Worksheet::new("Sheet1");
    let link = Hyperlink::new(0, 0, 0, 0, "rId1".to_string());
    sheet.add_hyperlink(link);

    assert_eq!(sheet.hyperlinks().len(), 1);
}

#[test]
fn test_hyperlinks_mut() {
    let mut sheet = Worksheet::new("Sheet1");
    let link = Hyperlink::new(0, 0, 0, 0, "rId1".to_string());
    sheet.add_hyperlink(link);

    let links = sheet.hyperlinks_mut();
    assert_eq!(links.len(), 1);
}

#[test]
fn test_add_comment() {
    let mut sheet = Worksheet::new("Sheet1");
    let comment = Record::new(0, 0, "Author".to_string(), "Comment text".to_string());
    sheet.add_comment(comment);

    assert_eq!(sheet.comments().len(), 1);
}

#[test]
fn test_set_auto_filter() {
    let mut sheet = Worksheet::new("Sheet1");
    sheet.set_auto_filter(0, 10, 0, 5);

    assert!(sheet.auto_filter.is_some());
    let af = sheet.auto_filter.unwrap();
    assert_eq!(af.row_first, 0);
    assert_eq!(af.row_last, 10);
    assert_eq!(af.col_first, 0);
    assert_eq!(af.col_last, 5);
}

#[test]
fn test_add_data_validation() {
    let mut sheet = Worksheet::new("Sheet1");
    let dv = Validation::new(3, "A1:A10".to_string());
    sheet.add_data_validation(dv);

    assert_eq!(sheet.data_validations().len(), 1);
    assert_eq!(sheet.data_validations()[0].validation_type, 3);
}

#[test]
fn test_add_conditional_formatting() {
    let mut sheet = Worksheet::new("Sheet1");
    let cf = Formatting::new(vec!["A1:A10".to_string()]);
    sheet.add_conditional_formatting(cf);

    assert_eq!(sheet.conditional_formattings().len(), 1);
}

#[test]
fn test_cell_data_types() {
    let mut sheet = Worksheet::new("Sheet1");

    // String
    sheet.set_cell(0, 0, "String");
    assert_eq!(
        sheet.get_cell(0, 0).and_then(|v| v.as_str()),
        Some("String")
    );

    // Integer - stored as CellValue::Int
    sheet.set_cell(0, 1, 42i32);
    match sheet.get_cell(0, 1) {
        Some(CellValue::Int(i)) => assert_eq!(*i, 42),
        _ => panic!("Expected Int(42)"),
    }

    // Float
    sheet.set_cell(0, 2, 1.5f64);
    assert_eq!(sheet.get_cell(0, 2).and_then(|v| v.as_float()), Some(1.5));

    // Bool - check by matching the enum variant directly
    sheet.set_cell(0, 3, true);
    match sheet.get_cell(0, 3) {
        Some(CellValue::Bool(b)) => assert!(*b),
        _ => panic!("Expected Bool(true)"),
    }
}

#[test]
fn test_worksheet_write_empty() {
    let sheet = Worksheet::new("Sheet1");
    let mut buffer = Vec::new();
    let mut writer = Encoder::new(&mut buffer, crate::raw::Limits::DEFAULT);
    let mut shared_strings = crate::writer::SharedStringsWriter::new();

    let result = sheet.write(&mut writer, &mut shared_strings);
    assert!(result.is_ok());
    assert!(!buffer.is_empty());
}

#[test]
fn test_worksheet_write_with_data() {
    let mut sheet = Worksheet::new("Sheet1");
    sheet.set_cell(0, 0, "Hello");
    sheet.set_cell(0, 1, 42.0);
    sheet.set_cell(1, 0, true);

    let mut buffer = Vec::new();
    let mut writer = Encoder::new(&mut buffer, crate::raw::Limits::DEFAULT);
    let mut shared_strings = crate::writer::SharedStringsWriter::new();

    let result = sheet.write(&mut writer, &mut shared_strings);
    assert!(result.is_ok());
    assert!(!buffer.is_empty());

    // Verify shared strings were added
    assert_eq!(shared_strings.len(), 1); // "Hello"
}

#[test]
fn test_column_info_struct() {
    let info = ColumnInfo {
        last_column: 2,
        width: Some(15.0),
        hidden: false,
        best_fit: true,
        outline_level: 0,
        collapsed: false,
        style_id: 0,
    };
    assert_eq!(info.width, Some(15.0));
    assert!(!info.hidden);
    assert!(info.best_fit);
}

#[test]
fn writes_best_fit_in_the_specified_column_flag() {
    let mut sheet = Worksheet::new("Sheet1");
    sheet.columns.insert(
        2,
        ColumnInfo {
            last_column: 2,
            width: Some(15.0),
            hidden: false,
            best_fit: true,
            outline_level: 0,
            collapsed: false,
            style_id: 0,
        },
    );
    let mut buffer = Vec::new();
    let mut writer = Encoder::new(&mut buffer, crate::raw::Limits::DEFAULT);
    let mut shared_strings = crate::writer::SharedStringsWriter::new();
    sheet.write(&mut writer, &mut shared_strings).unwrap();

    let record = Records::new(buffer.as_slice(), crate::raw::Limits::DEFAULT)
        .find_map(|record| {
            let record = record.unwrap();
            (record.kind() == kind::COL_INFO).then_some(record)
        })
        .unwrap();
    assert_eq!(
        binary::read_u16_le_at(record.payload(), 16).unwrap(),
        0x0006
    );
}

#[test]
fn test_row_info_struct() {
    let info = RowInfo {
        height: Some(20.0),
        hidden: true,
    };
    assert_eq!(info.height, Some(20.0));
    assert!(info.hidden);
}

#[test]
fn test_auto_filter_struct() {
    let af = AutoFilter {
        row_first: 0,
        row_last: 10,
        col_first: 0,
        col_last: 5,
    };
    assert_eq!(af.row_first, 0);
    assert_eq!(af.row_last, 10);
    assert_eq!(af.col_first, 0);
    assert_eq!(af.col_last, 5);
}

#[test]
fn test_cell_data_struct() {
    let cell = CellData {
        value: CellValue::String("Test".to_string()),
        style: 5,
        formula_binary: None,
        formula_flags: 0,
    };
    assert_eq!(cell.style, 5);
    assert_eq!(cell.value.as_str(), Some("Test"));
}

#[test]
fn writes_ms_xlsb_brt_fmla_num_layout_without_downgrading_formula() {
    let sheet = Worksheet::new("Sheet1");
    let cell = CellData {
        value: CellValue::Formula {
            formula: "C13*2".to_string(),
            cached_value: Some(Box::new(CellValue::Float(4.0))),
            is_array: false,
            array_range: None,
        },
        style: 0,
        formula_binary: None,
        formula_flags: 0,
    };
    let mut buffer = Vec::new();
    let mut writer = Encoder::new(&mut buffer, crate::raw::Limits::DEFAULT);
    let mut shared_strings = crate::writer::SharedStringsWriter::new();
    sheet
        .write_cell(&mut writer, 12, 1, &cell, &mut shared_strings)
        .unwrap();

    let mut expected = vec![0x09, 0x25]; // BrtFmlaNum, 37-byte payload
    expected.extend_from_slice(&1_u32.to_le_bytes()); // Cell.column
    expected.extend_from_slice(&[0; 4]); // style and phonetic flags
    expected.extend_from_slice(&4_f64.to_le_bytes()); // cached xnum
    expected.extend_from_slice(&0_u16.to_le_bytes()); // GrbitFmla
    expected.extend_from_slice(&11_u32.to_le_bytes()); // cce
    expected.extend_from_slice(&[
        0x44, 0x0C, 0x00, 0x00, 0x00, 0x02, 0xC0, 0x1E, 0x02, 0x00, 0x05,
    ]);
    expected.extend_from_slice(&0_u32.to_le_bytes()); // cb
    assert_eq!(buffer, expected);
}

#[test]
fn unsupported_formula_is_an_error_instead_of_a_cached_constant() {
    let mut sheet = Worksheet::new("Sheet1");
    sheet.set_cell(
        0,
        0,
        CellValue::Formula {
            formula: "UNSUPPORTED(A1)".to_string(),
            cached_value: Some(Box::new(CellValue::Float(42.0))),
            is_array: false,
            array_range: None,
        },
    );
    let mut buffer = Vec::new();
    let mut writer = Encoder::new(&mut buffer, crate::raw::Limits::DEFAULT);
    let mut shared_strings = crate::writer::SharedStringsWriter::new();
    let error = sheet.write(&mut writer, &mut shared_strings).unwrap_err();
    assert!(matches!(error, Error::UnsupportedFunction(name) if name == "UNSUPPORTED"));
}

#[test]
fn formula_without_cached_result_is_marked_for_recalculation() {
    let sheet = Worksheet::new("Sheet1");
    let cell = CellData {
        value: CellValue::Formula {
            formula: "1+1".to_string(),
            cached_value: None,
            is_array: false,
            array_range: None,
        },
        style: 0,
        formula_binary: None,
        formula_flags: 0,
    };
    let mut buffer = Vec::new();
    let mut writer = Encoder::new(&mut buffer, crate::raw::Limits::DEFAULT);
    let mut shared_strings = crate::writer::SharedStringsWriter::new();
    sheet
        .write_cell(&mut writer, 0, 0, &cell, &mut shared_strings)
        .unwrap();

    // Two-byte record header, then Cell (8) + cached xnum (8).
    assert_eq!(u16::from_le_bytes([buffer[18], buffer[19]]), 0x0002);
}

#[test]
fn writes_shared_definition_immediately_after_anchor_and_exp_followers() {
    use crate::package::records::Stream;

    let mut sheet = Worksheet::new("Sheet1");
    sheet.set_cell(2, 2, 10.0);
    sheet.set_cell(3, 2, 20.0);
    sheet.set_shared_formula(2, 2, 3, 2, "B3").unwrap();

    let mut buffer = Vec::new();
    let mut writer = Encoder::new(&mut buffer, crate::raw::Limits::DEFAULT);
    let mut shared_strings = crate::writer::SharedStringsWriter::new();
    sheet.write_cells(&mut writer, &mut shared_strings).unwrap();

    let mut iter = Stream::new(Cursor::new(buffer), crate::raw::Limits::DEFAULT);
    let mut records = Vec::new();
    while let Ok(record_type) = iter.read_type() {
        let mut data = Vec::new();
        iter.fill_buffer(&mut data).unwrap();
        records.push((record_type, data));
    }
    assert_eq!(
        records.iter().map(|record| record.0).collect::<Vec<_>>(),
        vec![
            kind::ROW_HDR,
            kind::FMLA_NUM,
            kind::SHR_FMLA,
            kind::ROW_HDR,
            kind::FMLA_NUM,
        ]
    );

    let group = Group::parse_shared(&records[2].1, crate::raw::Limits::DEFAULT).unwrap();
    assert_eq!(group.range.to_a1(), "C3:C4");
    for formula_record in [&records[1].1, &records[4].1] {
        let (placeholder, consumed) =
            ParsedFormula::parse(&formula_record[18..], crate::raw::Limits::DEFAULT).unwrap();
        assert_eq!(18 + consumed, formula_record.len());
        assert_eq!(placeholder.exp_cell().unwrap(), Some((2, 2)));
    }
}

#[test]
fn row_headers_encode_sparse_spans_at_xlsb_boundaries() {
    let mut sheet = Worksheet::new("Sheet1");
    sheet.set_cell(0, 0, "first");
    sheet.set_cell(0, 1_023, "edge");
    sheet.set_cell(0, 1_024, "next");
    sheet.set_cell(3, 7, "later");
    sheet.set_cell(1_048_575, 16_383, "last");

    let mut buffer = Vec::new();
    let mut writer = Encoder::new(&mut buffer, crate::raw::Limits::DEFAULT);
    let mut shared_strings = crate::writer::SharedStringsWriter::new();
    sheet.write_cells(&mut writer, &mut shared_strings).unwrap();
    let records = Records::new(&buffer, crate::raw::Limits::DEFAULT)
        .collect::<Result<Vec<_>, _>>()
        .unwrap();
    let rows = records
        .iter()
        .filter(|record| record.kind() == kind::ROW_HDR)
        .collect::<Vec<_>>();
    assert_eq!(rows.len(), 3);

    assert_eq!(
        u32::from_le_bytes(rows[0].payload()[0..4].try_into().unwrap()),
        0
    );
    assert_eq!(
        u32::from_le_bytes(rows[0].payload()[13..17].try_into().unwrap()),
        2
    );
    assert_eq!(
        u32::from_le_bytes(rows[0].payload()[17..21].try_into().unwrap()),
        0
    );
    assert_eq!(
        u32::from_le_bytes(rows[0].payload()[21..25].try_into().unwrap()),
        1_023
    );
    assert_eq!(
        u32::from_le_bytes(rows[0].payload()[25..29].try_into().unwrap()),
        1_024
    );
    assert_eq!(
        u32::from_le_bytes(rows[0].payload()[29..33].try_into().unwrap()),
        1_024
    );

    assert_eq!(
        u32::from_le_bytes(rows[1].payload()[0..4].try_into().unwrap()),
        3
    );
    assert_eq!(
        u32::from_le_bytes(rows[1].payload()[13..17].try_into().unwrap()),
        1
    );
    assert_eq!(
        u32::from_le_bytes(rows[1].payload()[17..21].try_into().unwrap()),
        7
    );
    assert_eq!(
        u32::from_le_bytes(rows[1].payload()[21..25].try_into().unwrap()),
        7
    );

    assert_eq!(
        u32::from_le_bytes(rows[2].payload()[0..4].try_into().unwrap()),
        1_048_575
    );
    assert_eq!(
        u32::from_le_bytes(rows[2].payload()[13..17].try_into().unwrap()),
        1
    );
    assert_eq!(
        u32::from_le_bytes(rows[2].payload()[17..21].try_into().unwrap()),
        16_383
    );
    assert_eq!(
        u32::from_le_bytes(rows[2].payload()[21..25].try_into().unwrap()),
        16_383
    );
}

#[test]
fn writes_unsupported_group_definition_losslessly() {
    use crate::package::records::Stream;
    use std::io::Cursor;

    let group = Group {
        kind: GroupKind::Array,
        range: Range::new(8, 8, 2, 2).unwrap(),
        formula: ParsedFormula {
            rgce: vec![0x23, 0x02, 0x00, 0x00, 0x00, 0x42, 0x01, 0xFF, 0x00],
            rgcb: Vec::new(),
        },
        always_calculate: true,
        unused_flags: 0,
    };
    let expected = group.to_record_data(crate::raw::Limits::DEFAULT).unwrap();
    let mut sheet = Worksheet::new("Sheet1");
    sheet.set_formula_group_binary(group).unwrap();

    let mut buffer = Vec::new();
    let mut writer = Encoder::new(&mut buffer, crate::raw::Limits::DEFAULT);
    let mut shared_strings = crate::writer::SharedStringsWriter::new();
    sheet.write_cells(&mut writer, &mut shared_strings).unwrap();

    let mut iter = Stream::new(Cursor::new(buffer), crate::raw::Limits::DEFAULT);
    let mut definition = None;
    while let Ok(record_type) = iter.read_type() {
        let mut data = Vec::new();
        iter.fill_buffer(&mut data).unwrap();
        if record_type == kind::ARR_FMLA {
            definition = Some(data);
        }
    }
    assert_eq!(definition.as_deref(), Some(expected.as_slice()));
}

fn authored_sparkline_groups(
    kinds: &[crate::sparkline::SparklineType],
) -> crate::sparkline::Groups {
    let groups = kinds
        .iter()
        .enumerate()
        .map(|(index, kind)| {
            let color = crate::sparkline::Color::rgb(12, 34, 56, 255, 0);
            let item = crate::sparkline::Sparkline::new(
                crate::sparkline::Location::new(index as u32, index as u32).unwrap(),
                None,
            );
            crate::sparkline::Group::new(
                *kind,
                crate::sparkline::Colors::uniform(color),
                vec![item],
                crate::sparkline::Limits::DEFAULT,
            )
            .unwrap()
        })
        .collect();
    crate::sparkline::Groups::new(groups, crate::sparkline::Limits::DEFAULT).unwrap()
}

#[test]
fn mutable_sparkline_set_clear_and_failures_are_atomic() {
    use crate::sparkline::{Formula, Group, Limits, Location, Sparkline, SparklineType};

    let original = authored_sparkline_groups(&[SparklineType::Line]);
    let mut sheet = Worksheet::new("Sheet1");
    sheet.set_sparkline_groups(original.clone()).unwrap();
    assert_eq!(sheet.sparkline_groups(), Some(&original));

    let over_limit = authored_sparkline_groups(&[SparklineType::Column, SparklineType::Stacked]);
    let limits = Limits::DEFAULT.with_groups(1).unwrap();
    assert!(
        sheet
            .set_sparkline_groups_bounded(over_limit, limits)
            .is_err()
    );
    assert_eq!(sheet.sparkline_groups(), Some(&original));

    let formula_item = Sparkline::new(
        Location::new(3, 3).unwrap(),
        Some(Formula::name(1, Limits::DEFAULT).unwrap()),
    );
    let formula_groups = crate::sparkline::Groups::new(
        vec![
            Group::new(
                SparklineType::Line,
                crate::sparkline::Colors::uniform(crate::sparkline::Color::rgb(0, 0, 0, 255, 0)),
                vec![formula_item],
                Limits::DEFAULT,
            )
            .unwrap(),
        ],
        Limits::DEFAULT,
    )
    .unwrap();
    sheet.set_sparkline_groups(formula_groups).unwrap();
    assert!(sheet.sparkline_groups().is_some());

    assert!(sheet.clear_sparkline_groups());
    assert!(sheet.sparkline_groups().is_none());
    assert!(!sheet.clear_sparkline_groups());
}

#[test]
fn writer_stages_all_sparkline_groups_at_the_canonical_sheet_tail() {
    use crate::sparkline::SparklineType;

    let groups = authored_sparkline_groups(&[
        SparklineType::Line,
        SparklineType::Column,
        SparklineType::Stacked,
    ]);
    let mut sheet = Worksheet::new("Sheet1");
    sheet.set_sparkline_groups(groups.clone()).unwrap();

    let mut buffer = Vec::new();
    let mut writer = Encoder::new(&mut buffer, crate::raw::Limits::DEFAULT);
    let mut shared_strings = crate::writer::SharedStringsWriter::new();
    sheet.write(&mut writer, &mut shared_strings).unwrap();

    let kinds = Records::new(&buffer, crate::raw::Limits::DEFAULT)
        .map(|record| record.unwrap().kind())
        .collect::<Vec<_>>();
    let mut expected_tail = vec![kind::FRT_BEGIN, kind::BEGIN_SPARKLINE_GROUPS];
    for _ in 0..3 {
        expected_tail.extend_from_slice(&[
            kind::BEGIN_SPARKLINE_GROUP,
            kind::BEGIN_SPARKLINES,
            kind::SPARKLINE,
            kind::END_SPARKLINES,
            kind::END_SPARKLINE_GROUP,
        ]);
    }
    expected_tail.extend_from_slice(&[kind::END_SPARKLINE_GROUPS, kind::FRT_END, kind::END_SHEET]);
    assert!(kinds.ends_with(&expected_tail));

    let reparsed =
        crate::sparkline::worksheet::read(&buffer, crate::sparkline::Limits::DEFAULT).unwrap();
    assert_eq!(reparsed.groups(), Some(&groups));
}

#[test]
fn classic_validation_preflight_encodes_once_across_repeated_publication() {
    use crate::writer::data_validation::SERIALIZED_RULES;
    let mut sheet = Worksheet::new("Data");
    let limits = crate::raw::Limits::DEFAULT;
    SERIALIZED_RULES.set(0);
    for row in 1..=94 {
        let mut validation = Validation::new(3, format!("I{row}"));
        validation.formula1 = Some("\"Yes,No\"".into());
        sheet.try_add_compiled_validation(validation).unwrap();
    }
    let write = |sheet: &Worksheet| {
        let mut bytes = Vec::new();
        sheet
            .write(
                &mut Encoder::new(&mut bytes, limits),
                &mut crate::writer::SharedStringsWriter::new(),
            )
            .unwrap();
        bytes
    };
    let first = write(&sheet);
    let invalid = Validation::new(3, "Z9".to_owned());
    assert!(sheet.try_add_compiled_validation(invalid).is_err());
    assert_eq!(write(&sheet), first);
    assert_eq!(
        Records::new(&first, limits)
            .map(Result::unwrap)
            .filter(|r| r.kind() == kind::D_VAL)
            .count(),
        94
    );
    assert_eq!(SERIALIZED_RULES.get(), 94);
    sheet.clear();
    assert!(
        !Records::new(&write(&sheet), limits)
            .map(Result::unwrap)
            .any(|r| r.kind() == kind::D_VAL)
    );
}

fn scalar(value: CellValue) -> CellData {
    CellData {
        value,
        style: 0,
        formula_binary: None,
        formula_flags: 0,
    }
}

fn reject_streamed_cell(builder: &mut Builder, row: u32, col: u32, data: CellData) -> Error {
    let cells = std::iter::once((row, col, data))
        .chain(std::iter::from_fn(|| panic!("read past an invalid cell")));
    let mut stream = Some((row, col, cells));
    builder.build_with_cells(|_| stream.take()).unwrap_err()
}

#[test]
fn streamed_bounds_errors_match_the_draft_binary_index_error() {
    for (row, col) in [(litchi_sheet::ROWS, 0), (0, litchi_sheet::COLUMNS)] {
        let mut sheet = Worksheet::new("Data");
        sheet.set_cell(row, col, "T");
        let mut draft = Builder::new();
        draft.add_worksheet(sheet);
        let Error::InvalidFormat(expected) = draft.build().unwrap_err() else {
            panic!("expected the draft binary index error");
        };
        assert_eq!(expected, "unable to generate worksheet binary index");

        let mut streamed = Builder::new();
        streamed.add_worksheet(Worksheet::new("Data"));
        let actual = reject_streamed_cell(&mut streamed, row, col, scalar("T".into()));
        assert!(matches!(actual, Error::InvalidFormat(message) if message == expected));
    }
}

#[test]
fn streamed_scalars_reject_formula_metadata_and_allow_retry() {
    let mut builder = Builder::new();
    builder.add_worksheet(Worksheet::new("Data"));
    let formula = ParsedFormula {
        rgce: vec![0x1e, 1, 0],
        rgcb: Vec::new(),
    };
    let mut with_tokens = scalar("T".into());
    with_tokens.formula_binary = Some(formula.clone());
    let mut with_flags = scalar(CellValue::Empty);
    with_flags.formula_flags = 2;
    for invalid in [with_tokens, with_flags] {
        assert!(matches!(
            reject_streamed_cell(&mut builder, 0, 0, invalid),
            Error::InvalidFormula(_)
        ));
    }

    let mut sheet = Worksheet::new("Data");
    sheet.set_cell_formula_binary(0, 0, CellValue::Float(1.0), formula.clone(), false, 0);
    let mut draft = Builder::new();
    draft.add_worksheet(sheet);
    let valid = CellData {
        value: CellValue::Formula {
            formula: String::new(),
            cached_value: Some(Box::new(CellValue::Float(1.0))),
            is_array: false,
            array_range: None,
        },
        style: 0,
        formula_binary: Some(formula),
        formula_flags: 0,
    };
    let mut stream = Some((0, 0, std::iter::once((0, 0, valid))));
    let retried = builder.build_with_cells(|_| stream.take()).unwrap();
    assert_eq!(
        retried.to_bytes().unwrap(),
        draft.build().unwrap().to_bytes().unwrap()
    );
}

#[test]
fn streamed_styles_must_fit_the_cell_header() {
    let mut builder = Builder::new();
    builder.add_worksheet(Worksheet::new("Data"));
    for style in [0x0100_0000, u32::MAX] {
        let mut cell = scalar("T".into());
        cell.style = style;
        assert!(matches!(
            reject_streamed_cell(&mut builder, 0, 0, cell),
            Error::Refused(reason) if reason.operation() == "build_xlsb"
                && reason.kind() == litchi_core::edit::RefusalKind::UnsupportedContent
        ));
    }
}

#[test]
fn streamed_rows_match_draft_bytes_and_leave_the_builder_reusable() {
    let rows = || {
        [
            (0, 3, CellValue::String("first".into())),
            (0, 4, CellValue::Empty),
            (0, 2048, CellValue::Float(2.5)),
            (9, 0, CellValue::Bool(true)),
            (9, 1, CellValue::String("first".into())),
        ]
        .into_iter()
    };
    let mut draft = Builder::new();
    let mut streamed = Builder::new();
    for (index, name) in ["A", "B"].into_iter().enumerate() {
        let mut sheet = Worksheet::new(name);
        sheet.set_row_hidden(9, true);
        if index == 1 {
            sheet.set_cell(0, 0, "last");
        }
        streamed.add_worksheet(sheet.clone());
        if index == 0 {
            for (row, col, value) in rows() {
                sheet.set_cell(row, col, value);
            }
        }
        draft.add_worksheet(sheet);
    }
    let expected = draft.build().unwrap().to_bytes().unwrap();
    let cells = || rows().map(|(row, col, value)| (row, col, scalar(value)));
    assert!(
        streamed
            .build_with_cells(|_| Some((9, 2048, cells().rev())))
            .is_err()
    );
    assert!(
        streamed
            .build_with_cells(|_| Some((9, 2049, cells())))
            .is_err()
    );
    assert!(
        streamed
            .build_with_cells(|_| Some((9, 2048, cells())))
            .is_err()
    );
    let invalid = cells().chain(std::iter::once((
        9,
        litchi_sheet::COLUMNS,
        scalar(CellValue::Empty),
    )));
    let mut invalid = Some((9, litchi_sheet::COLUMNS, invalid));
    assert!(matches!(
        streamed.build_with_cells(|_| invalid.take()),
        Err(Error::InvalidFormat(
            "unable to generate worksheet binary index"
        ))
    ));
    for _ in 0..2 {
        let package = streamed
            .build_with_cells(|i| (i == 0).then(|| (9, 2048, cells())))
            .unwrap();
        assert_eq!(package.to_bytes().unwrap(), expected);
    }
}
