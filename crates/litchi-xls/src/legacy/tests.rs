//! Excel 4.0 and Excel 5.0/95 streams built record by record.

use crate::error::{EncryptionKind, LimitKind};
use crate::records::BiffVersion;
use crate::{Defect, Error as ReaderError, OpenOptions, Package, SourceLimits, biff4, biff5};
use litchi_core::sheet::{Cell as _, CellValue};

fn record(kind: u16, payload: &[u8]) -> Vec<u8> {
    let mut out = kind.to_le_bytes().to_vec();
    out.extend_from_slice(&u16::try_from(payload.len()).unwrap().to_le_bytes());
    out.extend_from_slice(payload);
    out
}

fn cell(row: u16, column: u16, xf: u16) -> Vec<u8> {
    [row, column, xf]
        .iter()
        .flat_map(|value| value.to_le_bytes())
        .collect()
}

fn number(row: u16, column: u16, xf: u16, value: f64) -> Vec<u8> {
    let mut payload = cell(row, column, xf);
    payload.extend_from_slice(&value.to_le_bytes());
    record(0x0203, &payload)
}

fn label(row: u16, column: u16, text: &[u8]) -> Vec<u8> {
    let mut payload = cell(row, column, 15);
    payload.extend_from_slice(&u16::try_from(text.len()).unwrap().to_le_bytes());
    payload.extend_from_slice(text);
    record(0x0204, &payload)
}

/// A FORMULA record whose cached result is the text in the STRING record
/// that follows, without formula tokens.
fn string_formula(kind: u16, row: u16, column: u16) -> Vec<u8> {
    let mut payload = cell(row, column, 15);
    payload.extend_from_slice(&[0, 0, 0, 0, 0, 0, 0xFF, 0xFF]);
    payload.extend_from_slice(&[0; 6]);
    payload.extend_from_slice(&0_u16.to_le_bytes());
    record(kind, &payload)
}

fn string(text: &[u8]) -> Vec<u8> {
    let mut payload = u16::try_from(text.len()).unwrap().to_le_bytes().to_vec();
    payload.extend_from_slice(text);
    record(0x0207, &payload)
}

/// An Excel 4.0 font: height, flags, colour, name.
fn biff4_font(name: &[u8]) -> Vec<u8> {
    let mut payload = vec![0xC8, 0, 0, 0, 0xFF, 0x7F, u8::try_from(name.len()).unwrap()];
    payload.extend_from_slice(name);
    record(0x0231, &payload)
}

fn biff4_format(code: &[u8]) -> Vec<u8> {
    let mut payload = vec![0, 0, u8::try_from(code.len()).unwrap()];
    payload.extend_from_slice(code);
    record(0x041E, &payload)
}

/// An Excel 4.0 XF with font 0 and format ordinal `format`.
fn biff4_xf(format: u8, style: bool) -> Vec<u8> {
    let flags: u16 = if style { 0xFFF5 } else { 0x0001 };
    let mut payload = vec![0, format];
    payload.extend_from_slice(&flags.to_le_bytes());
    payload.extend_from_slice(&[0x20, 0, 0, 0xCE, 0, 0, 0, 0]);
    record(0x0443, &payload)
}

/// An Excel 4.0 worksheet with the default style table (15 style XFs, a
/// default cell XF 15 and a date XF 16) and `body` before its EOF.
fn biff4_stream(body: &[u8]) -> Vec<u8> {
    let mut stream = record(0x0409, &[0, 0, 0x10, 0, 0, 0]);
    stream.extend(record(0x0042, &1252_u16.to_le_bytes()));
    for _ in 0..5 {
        stream.extend(biff4_font(b"Arial"));
    }
    stream.extend(biff4_format(b"General"));
    stream.extend(biff4_format(b"m/d/yy"));
    for _ in 0..15 {
        stream.extend(biff4_xf(0, true));
    }
    stream.extend(biff4_xf(0, false));
    stream.extend(biff4_xf(1, false));
    stream.extend_from_slice(body);
    stream.extend(record(0x000A, &[]));
    stream
}

fn open(bytes: &[u8]) -> Package {
    Package::from_bytes(bytes).unwrap()
}

fn open_with_budget(bytes: &[u8], maximum: usize) -> Result<Package, crate::package::Error> {
    let limits = SourceLimits::builder()
        .max_aggregate_bytes(maximum)
        .unwrap()
        .build()
        .unwrap();
    Package::from_bytes_with_options(bytes, OpenOptions::new().source_limits(limits))
}

fn value(package: &Package, sheet: usize, row: u32, column: u32) -> Option<CellValue> {
    let workbook = package.workbook();
    let reader = workbook.reader_ref().unwrap();
    reader
        .xls_worksheet(sheet)
        .unwrap()
        .get_cell(row, column)
        .map(|cell| cell.value().clone())
}

fn count(package: &Package, defect: impl Into<Defect>) -> usize {
    package.workbook().tolerance_report().unwrap().count(defect)
}

/// A compound file holding `stream` as its `Book` stream.
fn compound_file(stream: Vec<u8>, vba: bool) -> Vec<u8> {
    let mut ole = litchi_cfb::writer::OleWriter::new();
    ole.create_stream_owned(&["Book"], stream).unwrap();
    if vba {
        ole.create_stream_owned(&["_VBA_PROJECT_CUR", "PROJECT"], b"ID=\"{}\"".to_vec())
            .unwrap();
    }
    let mut output = std::io::Cursor::new(Vec::new());
    ole.write_to(&mut output).unwrap();
    output.into_inner()
}

/// An Excel 5.0 font: height, flags, colour, weight, script, underline,
/// family, charset, reserved, name.
fn biff5_font() -> Vec<u8> {
    let mut payload = vec![0xC8, 0, 0, 0, 0xFF, 0x7F, 0x90, 0x01, 0, 0, 0, 0, 0, 0, 5];
    payload.extend_from_slice(b"Arial");
    record(0x0031, &payload)
}

fn biff5_xf(style: bool, format: u16) -> Vec<u8> {
    let flags: u16 = if style { 0xFFF5 } else { 0x0001 };
    let mut payload = 0_u16.to_le_bytes().to_vec();
    payload.extend_from_slice(&format.to_le_bytes());
    payload.extend_from_slice(&flags.to_le_bytes());
    payload.extend_from_slice(&[0x20, 0, 0xC0, 0x20, 0, 0, 0, 0, 0, 0]);
    record(0x00E0, &payload)
}

fn boundsheet(position: u32, sheet_type: u8, name: &[u8]) -> Vec<u8> {
    let mut payload = position.to_le_bytes().to_vec();
    payload.extend_from_slice(&[0, sheet_type, u8::try_from(name.len()).unwrap()]);
    payload.extend_from_slice(name);
    record(0x0085, &payload)
}

/// An Excel 5.0/95 `Book` stream with one BOUNDSHEET per `(type, name,
/// substream)`; each substream is written after the globals and its
/// position patched in.
fn biff5_stream(globals_body: &[u8], sheets: &[(u8, &[u8], Vec<u8>)]) -> Vec<u8> {
    let mut globals = record(0x0809, &[0, 5, 5, 0, 0x83, 0x15, 0xCC, 0x07]);
    globals.extend(record(0x0042, &1252_u16.to_le_bytes()));
    for _ in 0..5 {
        globals.extend(biff5_font());
    }
    for _ in 0..15 {
        globals.extend(biff5_xf(true, 0));
    }
    globals.extend(biff5_xf(false, 0));
    globals.extend(biff5_xf(false, 14));
    globals.extend_from_slice(globals_body);
    let mut positions = Vec::new();
    for (sheet_type, name, _) in sheets {
        positions.push(globals.len());
        globals.extend(boundsheet(0, *sheet_type, name));
    }
    globals.extend(record(0x000A, &[]));
    for ((_, _, substream), at) in sheets.iter().zip(positions) {
        let position = u32::try_from(globals.len()).unwrap();
        globals[at + 4..at + 8].copy_from_slice(&position.to_le_bytes());
        globals.extend_from_slice(substream);
    }
    globals
}

fn biff5_worksheet(dt: u16, body: &[u8]) -> Vec<u8> {
    let mut payload = vec![0, 5];
    payload.extend_from_slice(&dt.to_le_bytes());
    payload.extend_from_slice(&[0x83, 0x15, 0xCC, 0x07]);
    let mut stream = record(0x0809, &payload);
    stream.extend_from_slice(body);
    stream.extend(record(0x000A, &[]));
    stream
}

#[test]
fn excel4_worksheet_reads_values_dates_and_formula_results() {
    let mut body = label(0, 0, b"Caf\xe9");
    body.extend(number(1, 0, 15, 2.5));
    body.extend(number(2, 0, 16, 36_526.0));
    body.extend(string_formula(0x0406, 3, 0));
    body.extend(string(b"result"));
    body.extend(record(0x0205, &[4, 0, 0, 0, 15, 0, 1, 0]));
    let bytes = biff4_stream(&body);
    let package = open(&bytes);
    assert_eq!(package.legacy_version(), Some(BiffVersion::Biff4));
    let workbook = package.workbook();
    assert_eq!(workbook.worksheet_names().unwrap(), ["Sheet1"]);
    assert_eq!(
        value(&package, 0, 0, 0),
        Some(CellValue::String("Café".into()))
    );
    assert_eq!(value(&package, 0, 1, 0), Some(CellValue::Float(2.5)));
    assert_eq!(
        value(&package, 0, 2, 0),
        Some(CellValue::DateTime(36_526.0))
    );
    assert_eq!(
        value(&package, 0, 3, 0),
        Some(CellValue::String("result".into()))
    );
    assert_eq!(value(&package, 0, 4, 0), Some(CellValue::Bool(true)));
    assert_eq!(count(&package, biff4::Defect::FormulaText), 1);
    assert_eq!(package.to_bytes().unwrap(), bytes);
    let mut written = Vec::new();
    package.write_to(&mut written).unwrap();
    assert_eq!(written, bytes);
    assert_eq!(package.source_bytes().unwrap(), bytes);
}

#[test]
fn excel4_edits_refuse_naming_the_version() {
    let package = open(&biff4_stream(&number(0, 0, 15, 1.0)));
    let refused = |error: ReaderError| {
        assert!(
            matches!(
                error,
                ReaderError::ReadOnly {
                    version: BiffVersion::Biff4,
                    ..
                }
            ),
            "{error:?}"
        );
        let message = error.to_string();
        assert!(
            message.contains("Excel 4.0") && message.contains("XLSX"),
            "{message}"
        );
    };
    let crate::package::edit::Error::CellValues(error) = package.edit().unwrap_err() else {
        panic!("a typed edit refusal");
    };
    refused(error);
    let crate::package::metadata::Error::Package(crate::package::Error::Reader(error)) =
        package.edit_metadata().unwrap_err()
    else {
        panic!("a typed metadata refusal");
    };
    refused(error);
    assert!(matches!(
        package.edit_sheet_visibility(),
        Err(ReaderError::ReadOnly { .. })
    ));
    assert!(matches!(
        package.edit_comments(),
        Err(ReaderError::ReadOnly { .. })
    ));
    assert!(package.edit_sheet_features().is_err());
    assert!(package.edit_property_sets().is_err());
    assert!(package.edit_charts().is_err());
    assert!(package.edit_ole_objects().is_err());
    assert!(package.edit_user_names().is_err());
    assert!(package.edit_pivot_views().is_err());
}

#[test]
fn excel5_workbook_reads_its_sheets_and_records_what_it_leaves_out() {
    let mut first = number(0, 0, 16, 36_526.0);
    first.extend(label(0, 1, b"text"));
    // MULRK: row 1, columns 0-1, RK 1 and 2 (integers, shifted by two).
    first.extend(record(
        0x00BD,
        &[1, 0, 0, 0, 15, 0, 6, 0, 0, 0, 15, 0, 10, 0, 0, 0, 1, 0],
    ));
    first.extend(string_formula(0x0006, 2, 0));
    first.extend(label(3, 0, b"no string"));
    first.extend(record(0x00E5, &[1, 0, 5, 0, 6, 0, 0, 0, 1, 0]));
    let second = biff5_worksheet(0x0010, &label(0, 0, b"second"));
    let chart = biff5_worksheet(0x0020, &[]);
    let dialog = biff5_worksheet(0x0010, &record(0x0081, &0x0010_u16.to_le_bytes()));
    let stream = biff5_stream(
        &record(0x0018, &[0; 14]),
        &[
            (0, b"A/B", biff5_worksheet(0x0010, &first)),
            (0, b"Two", second),
            (2, b"Chart1", chart),
            (0, b"Dialog1", dialog),
        ],
    );
    let bytes = compound_file(stream, true);
    let package = open(&bytes);
    assert_eq!(package.legacy_version(), Some(BiffVersion::Biff5));
    assert_eq!(
        package.workbook().worksheet_names().unwrap(),
        ["A_B", "Two"]
    );
    assert_eq!(
        value(&package, 0, 0, 0),
        Some(CellValue::DateTime(36_526.0))
    );
    assert_eq!(
        value(&package, 0, 0, 1),
        Some(CellValue::String("text".into()))
    );
    assert_eq!(value(&package, 0, 1, 0), Some(CellValue::Float(1.0)));
    assert_eq!(value(&package, 0, 1, 1), Some(CellValue::Float(2.0)));
    // The formula's STRING record is missing: the label that follows is
    // read on its own and the formula cell reads as empty text.
    assert_eq!(
        value(&package, 0, 2, 0),
        Some(CellValue::String(String::new()))
    );
    assert_eq!(
        value(&package, 0, 3, 0),
        Some(CellValue::String("no string".into()))
    );
    assert_eq!(
        value(&package, 1, 0, 0),
        Some(CellValue::String("second".into()))
    );
    let workbook = package.workbook();
    let reader = workbook.reader_ref().unwrap();
    assert_eq!(reader.xls_worksheet(0).unwrap().merged_cells().len(), 1);
    assert_eq!(count(&package, biff5::Defect::SheetName), 1);
    assert_eq!(count(&package, biff5::Defect::SheetContent), 2);
    assert_eq!(count(&package, biff5::Defect::MissingStringResult), 1);
    assert_eq!(count(&package, biff5::Defect::DefinedNames), 1);
    assert_eq!(count(&package, biff5::Defect::VbaProject), 1);
    assert_eq!(package.to_bytes().unwrap(), bytes);
    assert!(matches!(
        package.edit_sheet_visibility(),
        Err(ReaderError::ReadOnly {
            version: BiffVersion::Biff5,
            ..
        })
    ));
}

#[test]
fn repeated_cells_keep_the_later_record() {
    let mut body = number(0, 1, 15, 1.0);
    body.extend(number(0, 0, 15, 2.0));
    body.extend(number(0, 1, 15, 3.0));
    let package = open(&biff4_stream(&body));
    assert_eq!(value(&package, 0, 0, 1), Some(CellValue::Float(3.0)));
    assert_eq!(value(&package, 0, 0, 0), Some(CellValue::Float(2.0)));
    assert_eq!(count(&package, biff4::Defect::DuplicateCell), 1);
}

#[test]
fn text_outside_the_code_page_is_replaced_and_recorded() {
    // Windows-874 does not map 0xFC.
    let mut stream = record(0x0409, &[0, 0, 0x10, 0, 0, 0]);
    stream.extend(record(0x0042, &874_u16.to_le_bytes()));
    stream.extend(label(0, 0, b"a\xfcb"));
    stream.extend(record(0x000A, &[]));
    let package = open(&stream);
    assert_eq!(
        value(&package, 0, 0, 0),
        Some(CellValue::String("a\u{fffd}b".into()))
    );
    assert_eq!(count(&package, biff4::Defect::TextDecoding), 1);

    let mut stream = record(0x0409, &[0, 0, 0x10, 0, 0, 0]);
    stream.extend(record(0x0042, &0x1234_u16.to_le_bytes()));
    stream.extend(label(0, 0, b"abc"));
    stream.extend(record(0x000A, &[]));
    let package = open(&stream);
    assert_eq!(
        value(&package, 0, 0, 0),
        Some(CellValue::String("abc".into()))
    );
    assert_eq!(
        count(&package, crate::EncodingDefect::UnsupportedCodePage),
        1
    );
}

#[test]
fn malformed_records_and_trailing_bytes_are_recorded() {
    let mut body = record(0x0203, &[0, 0]);
    body.extend(record(0x1234, &[1, 2, 3]));
    let mut bytes = biff4_stream(&body);
    bytes.extend_from_slice(&[0, 0, 0]);
    let package = open(&bytes);
    assert_eq!(count(&package, biff4::Defect::MalformedRecord), 1);
    assert_eq!(count(&package, biff4::Defect::OtherRecord), 1);
    assert_eq!(count(&package, biff4::Defect::TrailingData), 1);
}

#[test]
fn filepass_is_a_typed_encryption_refusal() {
    let mut stream = record(0x0409, &[0, 0, 0x10, 0, 0, 0]);
    stream.extend(record(0x002F, &[1, 2, 3, 4]));
    stream.extend(record(0x000A, &[]));
    let Err(crate::package::Error::Reader(error)) = Package::from_bytes(&stream) else {
        panic!("an encrypted Excel 4.0 worksheet is refused");
    };
    assert!(matches!(
        error,
        ReaderError::UnsupportedEncryption(EncryptionKind::LegacyXor(BiffVersion::Biff4))
    ));
    assert!(error.to_string().contains("Excel 4.0"));

    let stream = biff5_stream(&record(0x002F, &[1, 2, 3, 4]), &[]);
    let Err(crate::package::Error::Reader(error)) =
        Package::from_bytes(&compound_file(stream, false))
    else {
        panic!("an encrypted Excel 5.0/95 workbook is refused");
    };
    assert!(matches!(
        error,
        ReaderError::UnsupportedEncryption(EncryptionKind::LegacyXor(BiffVersion::Biff5))
    ));
}

#[test]
fn other_bare_streams_refuse_by_version() {
    for (bof, version) in [
        ([0x09, 0x00, 0x04, 0x00, 0x02, 0x00, 0x10, 0x00], 0x0200),
        ([0x09, 0x02, 0x06, 0x00, 0x00, 0x00, 0x10, 0x00], 0x0300),
        ([0x09, 0x04, 0x06, 0x00, 0x00, 0x00, 0x00, 0x01], 0x0400),
        ([0x09, 0x04, 0x06, 0x00, 0x00, 0x00, 0x20, 0x00], 0x0400),
    ] {
        let mut bytes = bof.to_vec();
        bytes.extend_from_slice(&[0, 0]);
        assert!(biff4::is_bare_stream(&bytes));
        let Err(crate::package::Error::Reader(ReaderError::UnsupportedBiffVersion(found))) =
            Package::from_bytes(&bytes)
        else {
            panic!("{bof:?} is refused by version");
        };
        assert_eq!(found, version);
    }
    assert!(!biff4::is_bare_stream(b"\x09\x08\x10\x00"));
}

/// Each decoded structure is charged against the aggregate limit before it
/// is allocated: a stream of a few kilobytes whose decoded content exceeds
/// the limit is refused with a typed limit error.
#[test]
fn every_decoded_structure_reaches_the_aggregate_limit() {
    const LIMIT: usize = 64 * 1024;
    let repeat = |item: &[u8], count: usize| item.repeat(count);
    let excel4_cases: [(&str, Vec<u8>); 10] = [
        (
            "cells",
            (0..2_000_u16)
                .flat_map(|row| number(row, 0, 15, 1.0))
                .collect(),
        ),
        (
            "text",
            (0..150_u16)
                .flat_map(|row| label(row, 0, &[b'x'; 200]))
                .collect(),
        ),
        ("fonts", repeat(&biff4_font(&[b'F'; 200]), 150)),
        ("formats", repeat(&biff4_format(&[b'0'; 200]), 150)),
        ("xfs", repeat(&biff4_xf(0, false), 2_000)),
        ("notes", {
            let mut note = cell(0, 0, 0)[..4].to_vec();
            note.extend_from_slice(&4_000_u16.to_le_bytes());
            note.extend_from_slice(&[b'n'; 2_000]);
            let mut part = vec![0xFF, 0xFF, 0, 0];
            part.extend_from_slice(&2_000_u16.to_le_bytes());
            part.extend_from_slice(&[b'n'; 2_000]);
            let mut notes = Vec::new();
            for row in 0..10_u16 {
                note[0..2].copy_from_slice(&row.to_le_bytes());
                notes.extend(record(0x001C, &note));
                notes.extend(record(0x001C, &part));
            }
            notes
        }),
        ("merges", {
            let mut payload = 1_000_u16.to_le_bytes().to_vec();
            payload.extend_from_slice(&[0; 8_000]);
            repeat(&record(0x00E5, &payload), 7)
        }),
        ("page breaks", {
            let mut payload = 4_000_u16.to_le_bytes().to_vec();
            payload.extend_from_slice(&[1; 8_000]);
            repeat(&record(0x001B, &payload), 7)
        }),
        (
            "rows",
            (0..2_000_u16)
                .flat_map(|row| {
                    let mut payload = row.to_le_bytes().to_vec();
                    payload.extend_from_slice(&[0, 0, 1, 0, 0x2C, 0x01, 0, 0, 0, 0, 0, 0, 15, 0]);
                    record(0x0208, &payload)
                })
                .collect(),
        ),
        (
            "columns",
            repeat(
                &record(0x007D, &[0, 0, 0, 0, 0, 9, 15, 0, 0, 0, 0, 0]),
                3_000,
            ),
        ),
    ];
    for (name, body) in excel4_cases {
        let bytes = biff4_stream(&body);
        assert!(bytes.len() < LIMIT, "{name}: {} bytes", bytes.len());
        match open_with_budget(&bytes, LIMIT) {
            Err(crate::package::Error::Reader(ReaderError::Limit {
                kind: LimitKind::AggregateBytes,
                ..
            })) => {},
            other => panic!("{name}: {other:?}"),
        }
    }
    // MULBLANK and MULRK count their cells before any is built.
    let mut mulblank = vec![0, 0, 0, 0];
    mulblank.extend(repeat(&15_u16.to_le_bytes(), 255));
    mulblank.extend_from_slice(&254_u16.to_le_bytes());
    let mut mulrk = vec![0, 0, 0, 0];
    mulrk.extend(repeat(&[15, 0, 6, 0, 0, 0], 255));
    mulrk.extend_from_slice(&254_u16.to_le_bytes());
    let catalog: Vec<u8> = (0..1_000_u16)
        .flat_map(|_| boundsheet(0, 2, &[b's'; 31]))
        .collect();
    for (name, sheet_body, globals_body) in [
        (
            "multiple blanks",
            repeat(&record(0x00BE, &mulblank), 40),
            Vec::new(),
        ),
        (
            "multiple numbers",
            repeat(&record(0x00BD, &mulrk), 20),
            Vec::new(),
        ),
        ("sheet catalog", Vec::new(), catalog),
    ] {
        let stream = biff5_stream(
            &globals_body,
            &[(0, b"Sheet1", biff5_worksheet(0x0010, &sheet_body))],
        );
        let bytes = compound_file(stream, false);
        assert!(bytes.len() < LIMIT, "{name}: {} bytes", bytes.len());
        match open_with_budget(&bytes, LIMIT) {
            Err(crate::package::Error::Reader(ReaderError::Limit {
                kind: LimitKind::AggregateBytes,
                ..
            })) => {},
            other => panic!("{name}: {other:?}"),
        }
    }
}

#[test]
fn truncated_streams_are_typed_errors() {
    let bytes = biff4_stream(&number(0, 0, 15, 1.0));
    for end in [10, bytes.len() - 4, bytes.len() - 1] {
        assert!(Package::from_bytes(&bytes[..end]).is_err(), "{end}");
    }
}

#[test]
fn notes_keep_their_text_without_an_author() {
    // A note on B3 whose text continues in a second NOTE record.
    let mut first = vec![2, 0, 1, 0];
    first.extend_from_slice(&11_u16.to_le_bytes());
    first.extend_from_slice(b"first ");
    let mut part = vec![0xFF, 0xFF, 0, 0];
    part.extend_from_slice(&5_u16.to_le_bytes());
    part.extend_from_slice(b"part2");
    let mut body = number(2, 1, 15, 1.0);
    body.extend(record(0x001C, &first));
    body.extend(record(0x001C, &part));
    let package = open(&biff4_stream(&body));
    let features = package
        .sheet_features(0, crate::sheet_features::FeatureSet::NOTES)
        .unwrap();
    assert_eq!(
        features.notes,
        [crate::sheet_features::Note {
            row: 2,
            column: 1,
            author: None,
            text: "first part2".into(),
            visible: false,
            object_id: 0,
        }]
    );
    let report = package.workbook().tolerance_report().unwrap();
    assert!(
        report
            .defects()
            .iter()
            .all(|entry| entry.defect() != Defect::Biff4(biff4::Defect::Biff8Limit)),
        "{report:?}"
    );
}
