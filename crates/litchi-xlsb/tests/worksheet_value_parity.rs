//! Compare the complete worksheet grid with its streaming scalar projection.
//! Rebuild just the sheet data in a real workbook so the surrounding package,
//! styles, strings and relationships are also exercised.

use litchi_core::sheet::{Cell as _, CellValue};
use litchi_core::{TextOutputError, TextOutputLimitKind, TextOutputOptions};
use litchi_xlsb::package::PackageError;
use litchi_xlsb::raw::{Encoder, Kind, Limits, Records, kind};
use litchi_xlsb::{Defect, LayoutDefect, SourceBackedWorkbook, ToleranceReport};
use soapberry_zip::office::{
    ArchiveLimits, ArchiveReader, StreamingArchiveLimits, StreamingArchiveWriter,
};
use std::io::Cursor;
use std::ops::ControlFlow;

#[path = "worksheet_value_parity/boundaries.rs"]
mod boundaries;
#[path = "worksheet_value_parity/dependencies.rs"]
mod dependencies;
#[path = "worksheet_value_parity/groups.rs"]
mod groups;
#[path = "worksheet_value_parity/mutations.rs"]
mod mutations;
#[path = "worksheet_value_parity/records.rs"]
mod records;

const SAMPLE: &[u8] = include_bytes!("../../../test-data/ooxml/xlsb/sample.xlsb");
const SHEET: &str = "xl/worksheets/sheet1.bin";
const NUMBER: [u8; 8] = 42.5f64.to_le_bytes();
const TOKENS: &[u8] = &[0x1e, 42, 0]; // PtgInt
const FORMULA: &[u8] = &[0, 0, 3, 0, 0, 0, 0x1e, 42, 0, 0, 0, 0, 0];

fn record(kind: Kind, data: &[u8]) -> Vec<u8> {
    let mut bytes = Vec::new();
    Encoder::new(&mut bytes, Limits::DEFAULT)
        .write_record(kind, data)
        .unwrap();
    bytes
}

fn cell(kind: Kind, column: u32, value: &[u8]) -> Vec<u8> {
    record(kind, &[&column.to_le_bytes()[..], &[0; 4], value].concat())
}

fn wide(text: &str) -> Vec<u8> {
    let count = u32::try_from(text.encode_utf16().count()).unwrap();
    let mut bytes = count.to_le_bytes().to_vec();
    bytes.extend(text.encode_utf16().flat_map(u16::to_le_bytes));
    bytes
}

fn first(data: &[u8], kind: Kind) -> litchi_xlsb::raw::Record<'_> {
    Records::new(data, Limits::DEFAULT)
        .map(Result::unwrap)
        .find(|r| r.kind() == kind)
        .unwrap()
}

fn change(data: &[u8], kind: Kind, edit: impl FnOnce(&mut Vec<u8>)) -> Vec<u8> {
    let target = first(data, kind);
    let start = target.offset();
    let end = start + record(kind, target.payload()).len();
    let mut payload = target.payload().to_vec();
    edit(&mut payload);
    [&data[..start], &record(kind, &payload), &data[end..]].concat()
}

fn sheet() -> Vec<u8> {
    ArchiveReader::new(SAMPLE, ArchiveLimits::default())
        .unwrap()
        .read(SHEET)
        .unwrap()
}

fn package(sheet: &[u8], deflate: bool, hidden: bool) -> Vec<u8> {
    repackage(SAMPLE, sheet, deflate, hidden)
}

fn repackage(source: &[u8], sheet: &[u8], deflate: bool, hidden: bool) -> Vec<u8> {
    replace_part(source, SHEET, sheet, deflate, hidden)
}

fn replace_part(
    source: &[u8],
    target: &str,
    payload: &[u8],
    deflate: bool,
    hidden: bool,
) -> Vec<u8> {
    let archive = ArchiveReader::new(source, ArchiveLimits::default()).unwrap();
    let mut writer = StreamingArchiveWriter::new(StreamingArchiveLimits::default());
    for name in archive.file_names() {
        let bytes = match name {
            name if name == target => payload.to_vec(),
            "xl/workbook.bin" if hidden => {
                change(&archive.read(name).unwrap(), kind::BUNDLE_SH, |d| d[0] = 1)
            },
            _ => archive.read(name).unwrap(),
        };
        if deflate {
            writer.write_deflated(name, &bytes).unwrap();
        } else {
            writer.write_stored(name, &bytes).unwrap();
        }
    }
    writer.finish_to_bytes().unwrap()
}

fn with_cells(cells: &[u8]) -> Vec<u8> {
    let data = sheet();
    let start = first(&data, kind::CELL_ISST).offset();
    let end = first(&data, kind::END_SHEET_DATA).offset();
    [&data[..start], cells, &data[end..]].concat()
}

fn with_body(body: &[u8]) -> Vec<u8> {
    let data = sheet();
    let start = first(&data, kind::ROW_HDR).offset();
    let end = first(&data, kind::END_SHEET_DATA).offset();
    [&data[..start], body, &data[end..]].concat()
}

fn row(index: u32) -> Vec<u8> {
    let mut header = first(&sheet(), kind::ROW_HDR).payload().to_vec();
    header[..4].copy_from_slice(&index.to_le_bytes());
    record(kind::ROW_HDR, &header)
}

fn rk(column: u32, value: i32) -> Vec<u8> {
    cell(kind::CELL_RK, column, &((value << 2) | 2).to_le_bytes())
}

fn formula(tokens: &[u8], extra: &[u8]) -> Vec<u8> {
    let mut frame = vec![2, 0];
    for stream in [tokens, extra] {
        frame.extend(u32::try_from(stream.len()).unwrap().to_le_bytes());
        frame.extend(stream);
    }
    frame
}

type Values = Vec<(u32, u32, CellValue)>;

fn read(
    bytes: &[u8],
    stream: bool,
    limits: Limits,
) -> Result<(Values, ToleranceReport), PackageError> {
    let book = SourceBackedWorkbook::from_reader_with_options(
        Cursor::new(bytes.to_vec()),
        litchi_xlsb::OpenOptions::new().raw_limits(limits),
    )?;
    let sheet = book.worksheet_by_index(0)?.unwrap();
    let mut values = Vec::new();
    if stream {
        let flow = sheet.visit_cached_values(|at, value| {
            values.push((at.row, at.column, value));
            ControlFlow::<()>::Continue(())
        })?;
        assert!(flow.is_continue());
    } else {
        for cell in sheet.grid()?.cells_in("A1:XFD1048576")? {
            let value = if cell.is_formula() {
                cell.cached_value().unwrap_or(&CellValue::Empty)
            } else {
                cell.value()
            };
            values.push((cell.row(), cell.column(), value.clone()));
        }
    }
    Ok((values, book.read_tolerance_report()?))
}

fn extensions(report: &ToleranceReport) -> Vec<(u16, u32)> {
    report
        .iter()
        .filter(|d| d.defect() == Defect::Layout(LayoutDefect::TrailingBytes))
        .map(|d| (d.record_type(), d.observed()))
        .collect()
}

#[track_caller]
fn compare(bytes: &[u8]) -> Result<Vec<(u16, u32)>, PackageError> {
    compare_with_limits(bytes, Limits::DEFAULT)
}

#[track_caller]
fn compare_with_limits(bytes: &[u8], limits: Limits) -> Result<Vec<(u16, u32)>, PackageError> {
    let grid = read(bytes, false, limits);
    let stream = read(bytes, true, limits);
    match (grid, stream) {
        (Ok((expected, grid_report)), Ok((actual, stream_report))) => {
            assert_eq!(expected.len(), actual.len());
            for ((r, c, left), (row, col, right)) in expected.iter().zip(&actual) {
                assert_eq!((r, c), (row, col));
                match (left, right) {
                    (CellValue::Float(x), CellValue::Float(y)) => {
                        assert_eq!(x.to_bits(), y.to_bits())
                    },
                    _ => assert_eq!(left, right, "cell ({r}, {c})"),
                }
            }
            assert_eq!(grid_report, stream_report);
            let repairs = extensions(&grid_report);
            Ok(repairs)
        },
        (Err(left), Err(right)) => {
            assert_eq!(format!("{left:?}"), format!("{right:?}"));
            Err(left)
        },
        (Err(e), Ok(_)) => panic!("only grid rejected sheet: {e:?}"),
        (Ok(_), Err(e)) => panic!("only visitor rejected sheet: {e:?}"),
    }
}

#[track_caller]
fn check(sheet: &[u8]) -> Result<Vec<(u16, u32)>, PackageError> {
    compare(&package(sheet, true, false))
}

#[test]
fn original_records_require_consistent_lengths() {
    let original = sheet();
    for (n, expected) in [(0u32, 17), (2, 33), (16, 145)] {
        let data = change(&original, kind::ROW_HDR, |d| {
            d[13..17].copy_from_slice(&n.to_le_bytes())
        });
        assert!(
            matches!(check(&data), Err(PackageError::InvalidLength { expected: size, found: 25 }) if size == expected)
        );
    }
    let short = change(&original, kind::ROW_HDR, |d| d.truncate(4));
    assert!(matches!(
        check(&short),
        Err(PackageError::InvalidLength {
            expected: 17,
            found: 4
        })
    ));
    let extra = change(&original, kind::CELL_RK, |d| d.push(0));
    assert_eq!(check(&extra).unwrap(), [(kind::CELL_RK.get(), 1)]);
    let cce = change(&original, kind::FMLA_NUM, |d| d[18..22].fill(0xff));
    assert!(matches!(check(&cce), Err(PackageError::InvalidFormula(_))));
    let cb = change(&original, kind::FMLA_NUM, |d| {
        d[39..43].copy_from_slice(&33u32.to_le_bytes())
    });
    assert!(matches!(
        check(&cb),
        Err(PackageError::InvalidLength {
            expected: 58,
            found: 25
        })
    ));
}

fn caches() -> [(Kind, Vec<u8>); 4] {
    [
        (kind::FMLA_NUM, NUMBER.to_vec()),
        (kind::FMLA_STRING, wide("title")),
        (kind::FMLA_BOOL, vec![1]),
        (kind::FMLA_ERROR, vec![7]),
    ]
}

#[test]
fn all_cached_types_check_both_formula_streams() {
    for (kind, cache) in caches() {
        let test = |cce: u32, tokens: &[u8], cb: u32| {
            let bytes = [
                &cache[..],
                &[0, 0],
                &cce.to_le_bytes(),
                tokens,
                &cb.to_le_bytes(),
            ]
            .concat();
            check(&with_cells(&cell(kind, 0, &bytes)))
        };
        assert!(matches!(
            test(u32::MAX, &[], 0),
            Err(PackageError::InvalidFormula(_))
        ));
        assert!(matches!(
            test(9, TOKENS, 0),
            Err(PackageError::InvalidLength {
                expected: 17,
                found: 11
            })
        ));
        assert!(matches!(
            test(3, TOKENS, 512),
            Err(PackageError::InvalidLength {
                expected: 523,
                found: 11
            })
        ));
        assert!(matches!(
            test(3, TOKENS, u32::MAX),
            Err(PackageError::Wire(
                litchi_xlsb::raw::Error::PayloadLimit { .. }
            ))
        ));
        assert!(test(3, TOKENS, 0).unwrap().is_empty());
    }
}

#[test]
fn raw_limits_apply_before_following_declared_formula_lengths() {
    for (kind, cached) in caches() {
        for start in [2, 9] {
            let mut frame = FORMULA.to_vec();
            frame[start..start + 4].copy_from_slice(&4097u32.to_le_bytes());
            let data = cell(kind, 0, &[&cached[..], &frame].concat());
            let bytes = package(&with_cells(&data), true, false);
            assert!(matches!(
                compare_with_limits(&bytes, Limits::new(4096, 4096)),
                Err(PackageError::Wire(litchi_xlsb::raw::Error::PayloadLimit {
                    length: 4097,
                    limit: 4096,
                    ..
                }))
            ));
        }
    }
}

#[test]
fn every_cell_kind_rejects_short_payloads_and_reports_extensions() {
    let mut kinds = vec![
        (kind::CELL_BLANK, vec![]),
        (kind::CELL_RK, 170u32.to_le_bytes().to_vec()),
        (kind::CELL_ERROR, vec![7]),
        (kind::CELL_BOOL, vec![1]),
        (kind::CELL_REAL, NUMBER.to_vec()),
        (kind::CELL_ST, wide("typed")),
        (kind::CELL_ISST, vec![0; 4]),
        (
            kind::CELL_R_STRING,
            [&[1][..], &wide("hello 📊"), &[1, 0, 0, 0, 0, 0, 0, 0]].concat(),
        ),
    ];
    kinds.extend(caches().map(|(kind, mut cache)| {
        cache.extend_from_slice(FORMULA);
        (kind, cache)
    }));
    for (kind, value) in kinds {
        let mut payload = vec![0; 8];
        payload.extend(value);
        let test = |p: &[u8]| check(&with_cells(&record(kind, p)));
        assert!(test(&payload).unwrap().is_empty(), "{kind:?}");
        for end in [7, payload.len() - 1] {
            assert!(test(&payload[..end]).is_err(), "{kind:?} at {end}");
        }
        payload.push(0);
        assert_eq!(test(&payload).unwrap(), [(kind.get(), 1)]);
        payload.extend_from_slice(&[0xaa, 0x55]);
        assert_eq!(test(&payload).unwrap(), [(kind.get(), 3)]);
    }
}

#[test]
fn scalar_conversions_coordinates_and_adjuncts() {
    let mut invalid = wide("bad?Z");
    invalid[10..12].copy_from_slice(&0xd800u16.to_le_bytes());
    let real = cell(kind::CELL_REAL, 0, &NUMBER);
    for data in [
        cell(kind::CELL_ISST, 0, &999_999u32.to_le_bytes()),
        cell(kind::CELL_REAL, 0, &(-0.0f64).to_le_bytes()),
        cell(kind::CELL_REAL, 0, &f64::NAN.to_le_bytes()),
        cell(kind::CELL_BOOL, 0, &[4]),
        cell(kind::CELL_ERROR, 0, &[0x55]),
        cell(kind::CELL_ST, 0, &wide("hello 😀Ω")),
        cell(kind::CELL_ST, 0, &invalid),
        cell(kind::CELL_ST, 0, &wide(&"X".repeat(32_768))),
        cell(kind::CELL_BOOL, 16_384, &[0]),
        real.repeat(2),
        [
            cell(kind::CELL_BOOL, 3, &[1]),
            real.clone(),
            cell(kind::CELL_BLANK, 3, &[]),
        ]
        .concat(),
        record(kind::CELL_META, &1u32.to_le_bytes()),
        [record(kind::CELL_META, &[]), real.clone()].concat(),
    ] {
        check(&with_cells(&data)).unwrap();
    }
    let mut outside = with_cells(&real);
    let after =
        first(&outside, kind::END_SHEET_DATA).offset() + record(kind::END_SHEET_DATA, &[]).len();
    outside.splice(after..after, real.clone());
    check(&outside).unwrap();
    let mut row = first(&sheet(), kind::ROW_HDR).payload().to_vec();
    row[..4].copy_from_slice(&1_048_576u32.to_le_bytes());
    for data in [
        [record(kind::ROW_HDR, &row), real].concat(),
        cell(kind::CELL_ST, 0, &[0xff; 4]),
        cell(kind::CELL_REAL, 0, &NUMBER[..6]),
        cell(
            kind::CELL_R_STRING,
            0,
            &[&[1][..], &wide("hi"), &0xffff_fffeu32.to_le_bytes()].concat(),
        ),
    ] {
        assert!(check(&with_cells(&data)).is_err());
    }
    compare(&package(&sheet(), true, true)).unwrap();
}

#[test]
fn stored_and_deflated_boundaries() {
    let data = sheet();
    let begin = first(&data, kind::BEGIN_SHEET_DATA).offset();
    let row = first(&data, kind::ROW_HDR);
    let prefix = &data[..first(&data, kind::CELL_ISST).offset()];
    let end = first(&data, kind::END_SHEET_DATA).offset();
    let after = end + record(kind::END_SHEET_DATA, &[]).len();
    assert!(check(&data[row.offset()..]).is_err());
    assert!(check(&data[begin..after]).is_err());
    let mut wide_sheet = change(&data[..row.offset()], kind::WS_DIM, |d| {
        d[4..8].copy_from_slice(&1_048_575u32.to_le_bytes());
        d[12..16].copy_from_slice(&16_383u32.to_le_bytes());
    });
    let mut header = row.payload()[..17].to_vec();
    header[13..].fill(0);
    wide_sheet.extend(record(kind::ROW_HDR, &header));
    for col in 0..16_384 {
        wide_sheet.extend(cell(kind::CELL_REAL, col, &NUMBER));
    }
    header[..4].copy_from_slice(&1_048_575u32.to_le_bytes());
    wide_sheet.extend(record(kind::ROW_HDR, &header));
    wide_sheet.extend(cell(kind::CELL_ST, 16_383, &wide("Last")));
    wide_sheet.extend_from_slice(&data[end..]);
    for deflate in [false, true] {
        for tail in [
            vec![0x81],
            vec![5, 0x80, 0x80],
            [vec![5, 0x80, 0x80, 0x80, 0x20], vec![0; 16]].concat(),
            [vec![5, 0xff, 0xff, 0xff, 0x7f], vec![0; 16]].concat(),
            vec![5, 0xff, 0xff, 0xff, 0xff, 0xff],
            [vec![6, 0xf0, 0xa2, 4], vec![b'1'; 66_000]].concat(),
            cell(kind::CELL_REAL, 0, &NUMBER),
        ] {
            assert!(compare(&package(&[prefix, &tail].concat(), deflate, false)).is_err());
        }
        let huge = wide(&("漢".repeat(32_765) + "😀"));
        let long_string = with_cells(&cell(kind::CELL_ST, 0, &huge));
        for bytes in [&data[..after], &long_string, &wide_sheet] {
            compare(&package(bytes, deflate, false)).unwrap();
        }
    }
}

#[test]
fn text_keeps_dense_tabs_and_charges_missing_cells_before_writing() {
    let body = [
        row(1),
        rk(3, 12),
        cell(kind::CELL_ST, 1, &wide("π")),
        rk(3, 42),
        row(3),
        rk(0, 7),
        cell(kind::CELL_BLANK, 4, &[]),
    ]
    .concat();
    let bytes = package(&with_body(&body), true, false);
    let book = SourceBackedWorkbook::from_reader(Cursor::new(bytes)).unwrap();
    let options = TextOutputOptions::new("|", "", 64, 4).with_empty_objects(false);
    let mut out = Vec::new();
    let error = book
        .write_text_to(&mut out, options.with_max_cells(19))
        .unwrap_err();
    assert!(matches!(error, TextOutputError::Limit { limit, .. }
        if limit.kind() == TextOutputLimitKind::Cells && limit.observed() == 20));
    assert!(out.is_empty());

    // Stop at the next sheet, after exactly four rows of five columns.
    let error = book
        .write_text_to(&mut out, options.with_max_cells(20))
        .unwrap_err();
    assert!(matches!(error, TextOutputError::Limit { limit, progress }
        if limit.kind() == TextOutputLimitKind::Cells && progress.objects_written() == 4));
    assert_eq!(out, "\t\t\t\t|\tπ\t\t42\t|\t\t\t\t|7\t\t\t\t".as_bytes());
}

#[test]
fn text_skips_explicit_blanks_without_losing_later_rows() {
    let body = [
        row(0),
        cell(kind::CELL_BLANK, 0, &[]),
        row(2),
        rk(0, 7),
        row(3),
        cell(kind::CELL_ST, 0, &wide("π")),
    ]
    .concat();
    let bytes = package(&with_body(&body), false, false);
    let book = SourceBackedWorkbook::from_reader(Cursor::new(bytes)).unwrap();
    let options = TextOutputOptions::new("|", "", 3, 4).with_empty_objects(false);
    let mut out = Vec::new();
    let error = book.write_text_to(&mut out, options).unwrap_err();
    assert!(matches!(error, TextOutputError::Limit { limit, progress }
        if limit.kind() == TextOutputLimitKind::OutputBytes && limit.observed() == 4
            && progress.objects_written() == 1 && progress.bytes_written() == 1));
    assert_eq!(out, b"7");
}

#[test]
fn implicit_row_zero_continues_across_its_first_header() {
    for (records, expected) in [
        (
            vec![rk(1, 11), row(0), rk(1, 99)],
            vec![(0, 1, CellValue::Int(99))],
        ),
        (
            vec![rk(1, 11), row(0), cell(kind::CELL_BLANK, 1, &[])],
            vec![(0, 1, CellValue::Empty)],
        ),
        (
            vec![rk(2, 2), row(0), rk(1, 1)],
            vec![(0, 1, CellValue::Int(1)), (0, 2, CellValue::Int(2))],
        ),
        (
            vec![rk(2, 2), rk(1, 1)],
            vec![(0, 1, CellValue::Int(1)), (0, 2, CellValue::Int(2))],
        ),
        (
            vec![rk(2, 2), row(1), rk(1, 1)],
            vec![(0, 2, CellValue::Int(2)), (1, 1, CellValue::Int(1))],
        ),
    ] {
        let bytes = package(&with_body(&records.concat()), true, false);
        compare(&bytes).unwrap();
        assert_eq!(read(&bytes, true, Limits::DEFAULT).unwrap().0, expected);
    }
}

#[test]
fn a_bad_row_header_cannot_commit_the_buffered_row() {
    for header in [record(kind::ROW_HDR, &[0; 4]), row(1_048_576)] {
        let data = with_body(&[rk(1, 11), header].concat());
        let bytes = package(&data, true, false);
        assert!(compare(&bytes).is_err());
        let book = SourceBackedWorkbook::from_reader(Cursor::new(bytes)).unwrap();
        let sheet = book.worksheet_by_index(0).unwrap().unwrap();
        let mut calls = 0;
        let result = sheet.visit_cached_values(|_, _| {
            calls += 1;
            ControlFlow::Break(())
        });
        assert!(result.is_err());
        assert_eq!(calls, 0);
    }
}

#[test]
fn repairs_are_published_once_after_complete_walks() {
    let extended = change(&sheet(), kind::CELL_RK, |d| d.push(0));
    for grid_first in [false, true] {
        let book = SourceBackedWorkbook::from_reader(Cursor::new(package(&extended, true, false)))
            .unwrap();
        let sheet = book.worksheet_by_index(0).unwrap().unwrap();
        let repairs = || extensions(&book.read_tolerance_report().unwrap());
        assert!(
            sheet
                .visit_cached_values(|_, _| ControlFlow::Break(()))
                .unwrap()
                .is_break()
        );
        assert!(repairs().is_empty());
        if grid_first {
            sheet.grid().unwrap();
        }
        for _ in 0..2 {
            assert!(
                sheet
                    .visit_cached_values(|_, _| ControlFlow::<()>::Continue(()))
                    .unwrap()
                    .is_continue()
            );
            assert_eq!(repairs(), [(kind::CELL_RK.get(), 1)]);
        }
        sheet.grid().unwrap();
        assert_eq!(repairs(), [(kind::CELL_RK.get(), 1)]);
        assert!(extensions(&book.tolerance_report()).is_empty());
    }
}
