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
    assert_eq!(count(&package, biff4::Defect::CodePage), 1);
}

#[test]
fn malformed_records_and_trailing_bytes_are_recorded() {
    let mut body = record(0x0203, &[0, 0]);
    body.extend(record(0x1234, &[1, 2, 3]));
    let mut bytes = biff4_stream(&body);
    bytes.extend_from_slice(&[1, 2, 3]);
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
        // The BOF needs a plausible record header after it.
        assert!(!biff4::is_bare_stream(&bytes));
        bytes.extend_from_slice(&record(0x000A, &[]));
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

#[test]
fn every_worksheet_position_is_read_once() {
    let sheet = biff5_worksheet(0x0010, &number(0, 0, 15, 1.0));
    // A second entry naming the same position, one naming a position
    // inside the globals, and one past the stream.
    let mut stream = biff5_stream(&[], &[(0, b"One", sheet)]);
    let globals_end = stream.len() - biff5_worksheet(0x0010, &number(0, 0, 15, 1.0)).len();
    let first = u32::try_from(globals_end).unwrap();
    let extra: Vec<u8> = [
        boundsheet(first, 0, b"Again"),
        boundsheet(0, 0, b"Inside"),
        boundsheet(u32::MAX, 0, b"Past"),
    ]
    .concat();
    // Insert the extra entries before the globals EOF, moving the sheet.
    let eof = globals_end - 4;
    stream.splice(eof..eof, extra.iter().copied());
    let moved = u32::try_from(globals_end + extra.len()).unwrap();
    let at = stream
        .windows(5)
        .position(|window| window[..2] == [0x85, 0x00] && window[4..] == first.to_le_bytes()[..1])
        .unwrap();
    stream[at + 4..at + 8].copy_from_slice(&moved.to_le_bytes());
    let again = stream
        .windows(9)
        .rposition(|window| window[..2] == [0x85, 0x00] && window[4..8] == first.to_le_bytes())
        .unwrap();
    stream[again + 4..again + 8].copy_from_slice(&moved.to_le_bytes());
    let package = open(&compound_file(stream, false));
    assert_eq!(package.workbook().worksheet_names().unwrap(), ["One"]);
    let report = package.workbook().tolerance_report().unwrap();
    let mut reasons: Vec<u32> = report
        .defects()
        .iter()
        .filter(|entry| entry.defect() == Defect::Biff5(biff5::Defect::SheetPosition))
        .map(|entry| entry.observed())
        .collect();
    reasons.sort_unstable();
    assert_eq!(reasons, [0, 1, 2]);
}

#[test]
fn a_worksheet_that_runs_into_the_next_one_is_not_read() {
    // The first sheet has no EOF before the second sheet's BOF.
    let mut unterminated = biff5_worksheet(0x0010, &number(0, 0, 15, 1.0));
    unterminated.truncate(unterminated.len() - 4);
    let stream = biff5_stream(
        &[],
        &[
            (0, b"Open", unterminated),
            (
                0,
                b"Closed",
                biff5_worksheet(0x0010, &number(0, 0, 15, 2.0)),
            ),
        ],
    );
    let package = open(&compound_file(stream, false));
    assert_eq!(package.workbook().worksheet_names().unwrap(), ["Closed"]);
    assert_eq!(value(&package, 0, 0, 0), Some(CellValue::Float(2.0)));
    let report = package.workbook().tolerance_report().unwrap();
    assert!(report.defects().iter().any(|entry| entry.defect()
        == Defect::Biff5(biff5::Defect::SheetPosition)
        && entry.observed() == 3));
}

#[test]
fn unlisted_substreams_and_trailing_bytes_are_recorded() {
    let mut stream = biff5_stream(
        &[],
        &[(
            0,
            b"Sheet1",
            biff5_worksheet(0x0010, &number(0, 0, 15, 1.0)),
        )],
    );
    stream.extend(biff5_worksheet(0x0020, &[]));
    let padded = [stream.clone(), vec![0; 7]].concat();
    stream.extend_from_slice(&[0, 0, 1, 0, 0, 0, 0]);
    let package = open(&compound_file(stream, false));
    assert_eq!(count(&package, biff5::Defect::UnlistedSubstream), 1);
    let report = package.workbook().tolerance_report().unwrap();
    assert!(report.defects().iter().any(|entry| entry.defect()
        == Defect::Biff5(biff5::Defect::TrailingData)
        && entry.observed() == 7));
    // Zero padding is not recorded.
    let package = open(&compound_file(padded, false));
    assert_eq!(count(&package, biff5::Defect::TrailingData), 0);
}

#[test]
fn repeated_and_invalid_sheet_names_are_repaired_in_linear_time() {
    // 3,000 sheets of one name need 3,000 distinct suffixes; each base name
    // keeps its next suffix, so this stays fast.
    let mut sheets: Vec<(u8, &[u8], Vec<u8>)> = vec![(0, b"A/B", biff5_worksheet(0x0010, &[]))];
    sheets.extend((0..3_000).map(|_| (0, &b"Data"[..], biff5_worksheet(0x0010, &[]))));
    let package = open(&compound_file(biff5_stream(&[], &sheets), false));
    let names = package.workbook().worksheet_names().unwrap();
    assert_eq!(names[0], "A_B");
    assert_eq!(names[1], "Data");
    assert_eq!(names[2], "Data (2)");
    assert_eq!(names[3_000], "Data (3000)");
    let report = package.workbook().tolerance_report().unwrap();
    let slash = report.defects().iter().find(|entry| {
        entry.defect() == Defect::Biff5(biff5::Defect::SheetName) && entry.observed() == 0x2F
    });
    assert!(slash.is_some(), "the forbidden character is recorded");
}

#[test]
fn the_displayed_sheet_flag_is_not_page_break_preview() {
    // WINDOW2 with gridlines, headers, zeros, outline symbols, the default
    // gridline colour, selected and displayed (0x06B6).
    let mut window = 0x06B6_u16.to_le_bytes().to_vec();
    window.extend_from_slice(&[0; 8]);
    let body = [number(0, 0, 15, 1.0), record(0x023E, &window)].concat();
    let package = open(&compound_file(
        biff5_stream(&[], &[(0, b"Sheet1", biff5_worksheet(0x0010, &body))]),
        false,
    ));
    let workbook = package.workbook();
    let reader = workbook.reader_ref().unwrap();
    let view = reader.xls_worksheet(0).unwrap().worksheet_view().unwrap();
    assert!(!view.is_page_break_preview());
    assert_eq!(count(&package, biff5::Defect::ViewFlags), 0);
}

#[test]
fn non_finite_numbers_read_as_the_num_error() {
    let mut body = number(0, 0, 15, f64::INFINITY);
    body.extend(number(1, 0, 15, f64::NAN));
    let package = open(&biff4_stream(&body));
    assert_eq!(
        value(&package, 0, 0, 0),
        Some(CellValue::Error("#NUM!".into()))
    );
    assert_eq!(
        value(&package, 0, 1, 0),
        Some(CellValue::Error("#NUM!".into()))
    );
    assert_eq!(count(&package, biff4::Defect::NonFiniteNumber), 2);
    let report = package.workbook().tolerance_report().unwrap();
    let infinity = report
        .defects()
        .iter()
        .find(|entry| entry.defect() == Defect::Biff4(biff4::Defect::NonFiniteNumber))
        .unwrap();
    // The high 32 bits of +infinity.
    assert_eq!(infinity.observed(), 0x7FF0_0000);
    // The cell-values view reads the workbook and keeps the original bytes.
    let snapshot = package.cell_values().unwrap();
    assert_eq!(snapshot.bytes(), package.source_bytes().unwrap());
    assert_eq!(snapshot.workbook_stream(), package.source_bytes().unwrap());
}

#[test]
fn excel5_cell_values_keep_the_original_bytes() {
    let bytes = compound_file(
        biff5_stream(
            &[],
            &[(
                0,
                b"Sheet1",
                biff5_worksheet(0x0010, &number(0, 0, 15, 1.0)),
            )],
        ),
        false,
    );
    let package = open(&bytes);
    let snapshot = package.cell_values().unwrap();
    assert_eq!(snapshot.bytes(), bytes);
    let ole = litchi_cfb::OleFile::open(
        std::io::Cursor::new(bytes.as_slice()),
        litchi_cfb::OleFileLimits::default(),
    );
    let book = ole.unwrap().open_stream(&["Book"]).unwrap();
    assert_eq!(snapshot.workbook_stream(), book);
    assert_eq!(snapshot.worksheet_count(), 1);
}

#[test]
fn excel4_built_in_format_codes_keep_their_identifiers() {
    // Format ordinal 1 is "0.00", ordinal 2 a custom code.
    let mut stream = record(0x0409, &[0, 0, 0x10, 0, 0, 0]);
    stream.extend(biff4_font(b"Arial"));
    stream.extend(biff4_format(b"General"));
    stream.extend(biff4_format(b"0.00"));
    stream.extend(biff4_format(b"0.0\\ \"kg\""));
    for _ in 0..15 {
        stream.extend(biff4_xf(0, true));
    }
    stream.extend(biff4_xf(1, false));
    stream.extend(biff4_xf(2, false));
    stream.extend(number(0, 0, 15, 1.0));
    stream.extend(number(0, 1, 16, 1.0));
    stream.extend(record(0x000A, &[]));
    let package = open(&stream);
    let workbook = package.workbook();
    let reader = workbook.reader_ref().unwrap();
    let sheet = reader.xls_worksheet(0).unwrap();
    let built_in = sheet.format_for_cell(0, 0).unwrap();
    assert_eq!(built_in.number_format_id(), 2);
    let custom = sheet.format_for_cell(0, 1).unwrap();
    assert!(custom.number_format_id() >= 164);
}

#[test]
fn formatting_repairs_name_the_original_records() {
    // An Excel 5.0 font with family 9 and an XF naming font 4 and an
    // undefined custom number format.
    let mut font = vec![0xC8, 0, 0, 0, 0xFF, 0x7F, 0x90, 0x01, 0, 0, 0, 9, 0, 0, 5];
    font.extend_from_slice(b"Arial");
    let mut xf = 4_u16.to_le_bytes().to_vec();
    xf.extend_from_slice(&300_u16.to_le_bytes());
    xf.extend_from_slice(&0x0001_u16.to_le_bytes());
    xf.extend_from_slice(&[0x20, 0, 0xC0, 0x20, 0, 0, 0, 0, 0, 0]);
    let globals = [record(0x0031, &font), record(0x00E0, &xf)].concat();
    let body = [number(0, 0, 17, 1.0), number(1, 0, 40, 1.0)].concat();
    let bytes = compound_file(
        biff5_stream(&globals, &[(0, b"Sheet1", biff5_worksheet(0x0010, &body))]),
        false,
    );
    let package = open(&bytes);
    let report = package.workbook().tolerance_report().unwrap();
    let find = |defect: biff5::Defect| {
        report
            .defects()
            .iter()
            .find(|entry| entry.defect() == Defect::Biff5(defect))
            .map(|entry| (entry.ordinal(), entry.observed()))
            .unwrap_or_else(|| panic!("{defect:?} in {report:?}"))
    };
    assert_eq!(find(biff5::Defect::FontFamily).1, 9);
    assert_eq!(find(biff5::Defect::FontReference).1, 4);
    assert_eq!(find(biff5::Defect::NumberFormatReference).1, 300);
    let (ordinal, observed) = find(biff5::Defect::XfReference);
    assert_eq!(observed, 40);
    assert!(ordinal > 0, "the cell record's offset");
    // Every entry is a legacy class: none comes from the internal copy.
    assert!(
        report
            .defects()
            .iter()
            .all(|entry| matches!(entry.defect(), Defect::Biff5(_))),
        "{report:?}"
    );
}

#[test]
fn setup_window_and_selection_fields_not_carried_are_recorded() {
    let mut setup = vec![200, 0, 100, 0, 1, 0, 1, 0, 1, 0];
    setup.extend_from_slice(&0x0011_u16.to_le_bytes());
    setup.extend_from_slice(&[0x2C, 0x01, 0x2C, 0x01]);
    setup.extend_from_slice(&0.5_f64.to_le_bytes());
    setup.extend_from_slice(&0.5_f64.to_le_bytes());
    setup.extend_from_slice(&2_u16.to_le_bytes());
    let mut window = 0x0236_u16.to_le_bytes().to_vec();
    window.extend_from_slice(&[0; 8]);
    // The active cell C5 lies outside the selected A1:B2.
    let mut selection = vec![3, 4, 0, 2, 0, 0, 0, 1, 0];
    selection.extend_from_slice(&[0, 0, 1, 0, 0, 1]);
    let body = [
        record(0x00A1, &setup),
        record(0x023E, &window),
        record(0x001D, &selection),
        record(0x0081, &0x04C1_u16.to_le_bytes()),
    ]
    .concat();
    let package = open(&compound_file(
        biff5_stream(&[], &[(0, b"Sheet1", biff5_worksheet(0x0010, &body))]),
        false,
    ));
    assert_eq!(count(&package, biff5::Defect::PaperSize), 1);
    assert_eq!(count(&package, biff5::Defect::PageSetupFields), 1);
    // The gridline colour is not the default (0x0020 clear).
    assert_eq!(count(&package, biff5::Defect::ViewFlags), 1);
    assert_eq!(count(&package, biff5::Defect::ActiveCell), 1);
    let report = package.workbook().tolerance_report().unwrap();
    assert!(
        report
            .defects()
            .iter()
            .all(|entry| matches!(entry.defect(), Defect::Biff5(_))),
        "{report:?}"
    );
}

#[test]
fn excel4_used_attribute_flags_are_recorded() {
    let mut stream = record(0x0409, &[0, 0, 0x10, 0, 0, 0]);
    stream.extend(biff4_font(b"Arial"));
    for _ in 0..15 {
        stream.extend(biff4_xf(0, true));
    }
    stream.extend(biff4_format(b"General"));
    stream.extend(biff4_format(b"0.0\\ \"kg\""));
    // Two cell XFs whose used-attribute flags (byte 5) are all clear: one
    // equal to its parent style, one with another number format.
    stream.extend(biff4_xf(0, false));
    stream.extend(biff4_xf(1, false));
    stream.extend(number(0, 0, 15, 1.0));
    stream.extend(record(0x000A, &[]));
    let package = open(&stream);
    let report = package.workbook().tolerance_report().unwrap();
    let entries: Vec<_> = report
        .defects()
        .iter()
        .filter(|entry| entry.defect() == Defect::Biff4(biff4::Defect::UsedAttributeFlags))
        .collect();
    assert_eq!(entries.len(), 1);
    assert_eq!(entries[0].observed(), 1, "only the differing XF counts");
}

#[test]
fn subnormal_numbers_and_negative_zero_read_as_zero() {
    let mut body = number(0, 0, 15, 8.7e-309);
    body.extend(number(1, 0, 15, -0.0));
    let package = open(&biff4_stream(&body));
    assert_eq!(value(&package, 0, 0, 0), Some(CellValue::Float(0.0)));
    assert_eq!(count(&package, biff4::Defect::SubnormalOrNegativeZero), 2);
    assert!(package.cell_values().is_ok());
}

/// Patch the position of the `BOUNDSHEET` entry named `name`.
fn set_position(stream: &mut [u8], name: &[u8], position: usize) {
    let mut entry = vec![0x85, 0x00];
    entry.extend_from_slice(&u16::try_from(7 + name.len()).unwrap().to_le_bytes());
    let at = stream
        .windows(entry.len() + 7 + name.len())
        .position(|window| window.starts_with(&entry) && window.ends_with(name))
        .unwrap();
    stream[at + 4..at + 8].copy_from_slice(&u32::try_from(position).unwrap().to_le_bytes());
}

#[test]
fn a_position_inside_a_worksheet_does_not_cut_it_short() {
    let first_body = [number(0, 0, 15, 1.0), number(1, 0, 15, 2.0)].concat();
    let first = biff5_worksheet(0x0010, &first_body);
    let first_len = first.len();
    let stream = biff5_stream(
        &[],
        &[
            (0, b"One", first),
            (0, b"Two", biff5_worksheet(0x0010, &number(0, 0, 15, 3.0))),
        ],
    );
    let one_at = stream.len() - first_len - biff5_worksheet(0x0010, &number(0, 0, 15, 3.0)).len();
    // Inside the first NUMBER record of "One", and on its record boundary.
    for inside in [one_at + 12 + 6, one_at + 12 + 18] {
        let mut stream = stream.clone();
        set_position(&mut stream, b"Two", inside);
        let package = open(&compound_file(stream, false));
        assert_eq!(
            package.workbook().worksheet_names().unwrap(),
            ["One"],
            "{inside}"
        );
        assert_eq!(value(&package, 0, 1, 0), Some(CellValue::Float(2.0)));
        let report = package.workbook().tolerance_report().unwrap();
        assert!(report.defects().iter().any(|entry| entry.defect()
            == Defect::Biff5(biff5::Defect::SheetPosition)
            && entry.observed() == 0));
    }
}

#[test]
fn a_dropped_active_sheet_falls_back_to_the_first_visible_one() {
    // The active tab 0, "Gone", points past the stream, and the next tab is
    // hidden: the first visible worksheet becomes active.
    let mut stream = biff5_stream(
        &[],
        &[
            (0, b"Gone", biff5_worksheet(0x0010, &[])),
            (0, b"Hidden", biff5_worksheet(0x0010, &[])),
            (0, b"Shown", biff5_worksheet(0x0010, &number(0, 0, 15, 1.0))),
        ],
    );
    set_position(&mut stream, b"Gone", 1 << 30);
    let mut entry = vec![0x85, 0x00, 13, 0x00];
    entry.extend_from_slice(&[0; 4]);
    let hidden = stream
        .windows(17)
        .position(|window| window[..4] == entry[..4] && window.ends_with(b"Hidden"))
        .unwrap();
    stream[hidden + 8] = 1;
    let package = open(&compound_file(stream, false));
    let workbook = package.workbook();
    assert_eq!(workbook.worksheet_names().unwrap(), ["Hidden", "Shown"]);
    let reader = workbook.reader_ref().unwrap();
    let window = reader.workbook_view().primary_window().unwrap();
    assert_eq!(window.active_sheet_index(), 1);
}

#[test]
fn excel5_record_types_name_the_original_records() {
    assert_eq!(biff5::Defect::FontFamily.record_type(), Some(0x0031));
    assert_eq!(biff4::Defect::FontFamily.record_type(), Some(0x0231));
    assert_eq!(biff4::Defect::FontReference.record_type(), Some(0x0443));
    assert_eq!(biff5::Defect::PageSetupFields.record_type(), Some(0x00A1));
    assert_eq!(biff5::Defect::ActiveCell.record_type(), Some(0x001D));
    assert_eq!(biff5::Defect::SheetName.record_type(), Some(0x0085));
    assert_eq!(biff5::Defect::OtherRecord.record_type(), None);
    assert_eq!(
        Defect::Biff5(biff5::Defect::PaperSize).record_type(),
        Some(0x00A1)
    );
}

#[test]
fn an_out_of_range_font_family_reads_from_its_low_nibble() {
    let mut font = vec![
        0xC8, 0, 0, 0, 0xFF, 0x7F, 0x90, 0x01, 0, 0, 0, 0x22, 0, 0, 5,
    ];
    font.extend_from_slice(b"Arial");
    let bytes = compound_file(
        biff5_stream(
            &record(0x0031, &font),
            &[(
                0,
                b"Sheet1",
                biff5_worksheet(0x0010, &number(0, 0, 15, 1.0)),
            )],
        ),
        false,
    );
    let package = open(&bytes);
    assert_eq!(count(&package, biff5::Defect::FontFamily), 1);
    let workbook = package.workbook();
    let fonts = workbook.reader_ref().unwrap().fonts();
    assert!(
        fonts
            .iter()
            .any(|font| font.family() == crate::FontFamily::Swiss),
        "0x22 reads as Swiss"
    );
}

#[test]
fn page_setup_fields_say_which_fields_are_not_read() {
    // Page order and draft printing, 300 dpi and two copies.
    let mut setup = vec![1, 0, 100, 0, 1, 0, 1, 0, 1, 0];
    setup.extend_from_slice(&0x0011_u16.to_le_bytes());
    setup.extend_from_slice(&[0x2C, 0x01, 0x2C, 0x01]);
    setup.extend_from_slice(&0.5_f64.to_le_bytes());
    setup.extend_from_slice(&0.5_f64.to_le_bytes());
    setup.extend_from_slice(&2_u16.to_le_bytes());
    // WINDOW2 with the 0x0800 bit set.
    let mut window = 0x08B6_u16.to_le_bytes().to_vec();
    window.extend_from_slice(&[0; 8]);
    let body = [record(0x00A1, &setup), record(0x023E, &window)].concat();
    let package = open(&compound_file(
        biff5_stream(&[], &[(0, b"Sheet1", biff5_worksheet(0x0010, &body))]),
        false,
    ));
    let report = package.workbook().tolerance_report().unwrap();
    let observed = |defect| {
        report
            .defects()
            .iter()
            .find(|entry| entry.defect() == Defect::Biff5(defect))
            .map(|entry| entry.observed())
    };
    assert_eq!(
        observed(biff5::Defect::PageSetupFields),
        Some(0x01 | 0x04 | 0x20 | 0x40)
    );
    assert_eq!(observed(biff5::Defect::ViewFlags), Some(0x08B6));
}

#[test]
fn a_workbook_whose_read_sheets_are_all_hidden_shows_the_first() {
    let mut stream = biff5_stream(
        &[],
        &[
            (0, b"Gone", biff5_worksheet(0x0010, &[])),
            (
                0,
                b"Hidden",
                biff5_worksheet(0x0010, &number(0, 0, 15, 1.0)),
            ),
        ],
    );
    set_position(&mut stream, b"Gone", 1 << 30);
    let hidden = stream
        .windows(17)
        .position(|window| window[..4] == [0x85, 0x00, 13, 0x00] && window.ends_with(b"Hidden"))
        .unwrap();
    stream[hidden + 8] = 1;
    let package = open(&compound_file(stream, false));
    assert_eq!(package.workbook().worksheet_names().unwrap(), ["Hidden"]);
    assert_eq!(count(&package, biff5::Defect::NoVisibleSheet), 1);
    assert_eq!(value(&package, 0, 0, 0), Some(CellValue::Float(1.0)));
}

/// A `WINDOW1` naming `active` as the active tab.
fn window1(active: u16) -> Vec<u8> {
    let mut payload = vec![0; 10];
    payload.extend_from_slice(&active.to_le_bytes());
    payload.extend_from_slice(&0_u16.to_le_bytes());
    payload.extend_from_slice(&1_u16.to_le_bytes());
    payload.extend_from_slice(&600_u16.to_le_bytes());
    record(0x003D, &payload)
}

#[test]
fn an_active_tab_naming_a_hidden_sheet_moves_to_the_first_visible_one() {
    // One visible and two hidden worksheets, as in a workbook whose
    // appendix sheets are hidden.
    for active in [1_u16, 2] {
        let mut stream = biff5_stream(
            &window1(active),
            &[
                (0, b"Shown", biff5_worksheet(0x0010, &number(0, 0, 15, 1.0))),
                (0, b"Two", biff5_worksheet(0x0010, &[])),
                (0, b"Three", biff5_worksheet(0x0010, &[])),
            ],
        );
        for name in [&b"Two"[..], b"Three"] {
            let header = [0x85, 0x00, u8::try_from(7 + name.len()).unwrap(), 0x00];
            let at = stream
                .windows(11 + name.len())
                .position(|window| window[..4] == header && window.ends_with(name))
                .unwrap();
            stream[at + 8] = 1;
        }
        let package = open(&compound_file(stream, false));
        let workbook = package.workbook();
        assert_eq!(
            workbook.worksheet_names().unwrap(),
            ["Shown", "Two", "Three"]
        );
        let reader = workbook.reader_ref().unwrap();
        let window = reader.workbook_view().primary_window().unwrap();
        assert_eq!(window.active_sheet_index(), 0, "active tab {active}");
        let report = workbook.tolerance_report().unwrap();
        assert!(
            report.defects().iter().any(|entry| entry.defect()
                == Defect::Biff5(biff5::Defect::HiddenTab)
                && entry.observed() == u32::from(active)),
            "{report:?}"
        );
    }
}

/// An Excel 5.0/95 workbook whose `\u{5}SummaryInformation` sector chain
/// cycles opens, and its tolerance report lists the container repair, as a
/// BIFF8 workbook's does.
#[test]
fn excel5_reports_an_unreadable_stream_of_its_container() {
    let mut bytes = std::fs::read(
        std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/govdocs1/xls/600796.xls"),
    )
    .unwrap();
    // The stream starts at sector 42; its first FAT link (in FAT sector 58)
    // is turned back to itself.
    let link = (58 + 1) * 512 + 42 * 4;
    assert_eq!(&bytes[link..link + 4], &43u32.to_le_bytes());
    bytes[link..link + 4].copy_from_slice(&42u32.to_le_bytes());
    let package = open(&bytes);
    assert_eq!(package.legacy_version(), Some(BiffVersion::Biff5));
    let unreadable = Defect::from(litchi_cfb::Defect::from(
        litchi_cfb::AllocationDefect::UnreadableStream(litchi_cfb::StreamChainFault::Cycle),
    ));
    assert_eq!(count(&package, unreadable), 1);
    assert_eq!(
        package.unreadable_property_set(),
        Some("\u{5}SummaryInformation")
    );
}

#[test]
fn excel5_keeps_omitted_charts_macros_and_dialogs_in_separate_groups() {
    use crate::upgrade::Change;
    let stream = biff5_stream(
        &[],
        &[
            (0, b"Data", biff5_worksheet(0x0010, &[])),
            (2, b"Chart", biff5_worksheet(0x0020, &[])),
            (1, b"Macro", biff5_worksheet(0x0040, &[])),
            (2, b"AnotherChart", biff5_worksheet(0x0020, &[])),
            (
                0,
                b"Dialog",
                biff5_worksheet(0x0010, &record(0x0081, &0x0010_u16.to_le_bytes())),
            ),
        ],
    );
    let bytes = compound_file(stream, true);
    let package = open(&bytes);
    let mut groups = package
        .legacy_content_omissions()
        .filter(|record| record.change == Change::SheetContent)
        .map(|record| (record.observed, record.count))
        .collect::<Vec<_>>();
    groups.sort_unstable();
    assert_eq!(groups, [(0, 1), (1, 1), (2, 2)]);
    assert!(
        package
            .legacy_content_omissions()
            .any(|record| record.change == Change::VbaProject)
    );
    assert_eq!(package.to_bytes().unwrap(), bytes);
}

#[test]
fn legacy_pivot_count_survives_lowering_to_the_compatibility_workbook() {
    let body = [
        record(crate::pivot_table::SXVIEW_TYPE, &[0; 44]),
        record(crate::pivot_table::SXVIEW_TYPE, &[0; 44]),
    ]
    .concat();
    let bytes = compound_file(
        biff5_stream(&[], &[(0, b"Summary", biff5_worksheet(0x0010, &body))]),
        false,
    );
    assert_eq!(open(&bytes).legacy_pivot_table_count(), 2);
}

fn numeric_formula(
    version: BiffVersion,
    row: u16,
    column: u16,
    cached: f64,
    tokens: &[u8],
) -> Vec<u8> {
    let mut data = cell(row, column, 15);
    data.extend(cached.to_le_bytes());
    let (kind, length_at) = if version == BiffVersion::Biff4 {
        (0x0406, 16)
    } else {
        (0x0006, 20)
    };
    data.resize(length_at, 0);
    data.extend(u16::try_from(tokens.len()).unwrap().to_le_bytes());
    data.extend(tokens);
    record(kind, &data)
}

#[test]
fn explicit_upgrade_translates_cell_references_and_preserves_the_source() {
    use crate::cell_values::{Reference, Value};
    for version in [BiffVersion::Biff4, BiffVersion::Biff5] {
        let mut body = number(0, 0, 15, 3.0);
        body.extend(numeric_formula(
            version,
            1,
            0,
            5.0,
            &[0x44, 0, 0xc0, 0, 0x1e, 2, 0, 0x03],
        ));
        body.extend(label(2, 0, b"Caf\xe9"));
        let input = if version == BiffVersion::Biff4 {
            biff4_stream(&body)
        } else {
            compound_file(
                biff5_stream(&[], &[(0, b"Data", biff5_worksheet(0x10, &body))]),
                false,
            )
        };
        let source = open(&input);
        let result = source.upgrade_to_biff8().unwrap();
        assert_eq!(result.report.formulas, 1);
        assert_eq!(result.report.text_cells, 1);
        assert_eq!(result.report.fonts, 5);
        assert_eq!(result.report.cell_formats, 17);
        let output = open(&result.package.to_bytes().unwrap());
        assert_eq!(output.legacy_version(), None);
        let sheet = output.reader_ref().unwrap().xls_worksheet(0).unwrap();
        assert_eq!(sheet.get_cell(1, 0).unwrap().formula(), Some("=(A1+2)"));
        assert_eq!(
            value(&output, 0, 2, 0),
            Some(CellValue::String("Café".into()))
        );
        let mut edit = output.edit().unwrap();
        edit.set_value(0usize, Reference::new(0, 0).unwrap(), Value::Number(4.0))
            .unwrap();
        let edited = edit.commit().unwrap().into_package();
        assert_eq!(
            value(&open(&edited.to_bytes().unwrap()), 0, 0, 0),
            Some(CellValue::Float(4.0))
        );
        assert!(source.edit().is_err());
        assert_eq!(source.to_bytes().unwrap(), input);
    }
}

#[test]
fn explicit_upgrade_counts_omissions_after_the_read_diagnostic_cap() {
    use crate::upgrade::Change;
    let mut body = number(0, 0, 15, 3.0);
    let total = u16::try_from(crate::ToleranceReport::RECORD_LIMIT + 10).unwrap();
    for kind in 0x7000..0x7000 + total {
        body.extend(record(kind, &[]));
    }
    // Unsupported defined-name index and external 3-D operand preserve only cached results.
    let mut name = vec![0x43, 1, 0];
    name.resize(15, 0);
    let mut external = vec![0x5a, 1, 0];
    external.resize(18, 0);
    body.extend(numeric_formula(BiffVersion::Biff5, 1, 0, 12.0, &name));
    body.extend(numeric_formula(BiffVersion::Biff5, 2, 0, 17.0, &external));
    // A macro-sheet function in an ordinary worksheet also keeps only its cached result.
    body.extend(numeric_formula(
        BiffVersion::Biff5,
        3,
        0,
        42.0,
        &[0x1e, 1, 0, 0x42, 1, 185, 0],
    ));
    body.extend(record(0x005d, &[0; 24]));
    let mut ole_picture = vec![0; 60];
    ole_picture[4] = 8;
    ole_picture[50] = 6;
    body.extend(record(0x005d, &ole_picture));
    body.extend(biff5_worksheet(0x20, &[]));
    let globals = [
        record(0x0018, &[]),
        record(0x0017, &[0]),
        record(0x0012, &[1, 0]),
        record(0x0013, &[0x34, 0x12]),
    ]
    .concat();
    let bytes = compound_file(
        biff5_stream(
            &globals,
            &[
                (0, b"Data", biff5_worksheet(0x10, &body)),
                (1, b"Macro", biff5_worksheet(0x40, &[])),
                (2, b"Chart", biff5_worksheet(0x20, &[])),
            ],
        ),
        true,
    );
    let result = crate::upgrade::to_biff8(&bytes, OpenOptions::new()).unwrap();
    for (change, min) in [
        (Change::DefinedNames, 1),
        (Change::FormulaName, 1),
        (Change::FormulaExternal, 1),
        (Change::MacroFormula, 1),
        (Change::MacroSheet, 1),
        (Change::EmbeddedChart, 1),
        (Change::DrawingObjects, 1),
        (Change::OleObject, 1),
        (Change::ChartSheet, 1),
    ] {
        assert!(
            result
                .report
                .records
                .iter()
                .any(|entry| entry.change == change && entry.count >= min),
            "{change:?}"
        );
    }
    assert!(
        result
            .report
            .records
            .iter()
            .any(|r| r.record_type == Some(0x7000 + total - 1))
    );
    assert!(
        result
            .report
            .records
            .iter()
            .any(|r| r.record_type == Some(0x17))
    );
    assert_eq!(
        result.package.workbook().worksheet_names().unwrap(),
        ["Data", "Macro", "Chart"]
    );
    assert_eq!(result.report.omitted_entries, ["_VBA_PROJECT_CUR"]);
    assert_eq!(result.report.protected_objects, 1);
    assert_eq!(
        result
            .package
            .reader_ref()
            .unwrap()
            .protection()
            .password()
            .raw(),
        0x1234
    );
    assert_eq!(
        value(&result.package, 0, 1, 0),
        Some(CellValue::Float(12.0))
    );
    assert_eq!(
        value(&result.package, 0, 2, 0),
        Some(CellValue::Float(17.0))
    );
}

#[test]
fn explicit_upgrade_rejects_encryption_limits_and_other_versions() {
    for (input, version) in [
        (biff4_stream(&record(0x002f, &[0; 4])), BiffVersion::Biff4),
        (
            compound_file(biff5_stream(&record(0x002f, &[0; 4]), &[]), false),
            BiffVersion::Biff5,
        ),
    ] {
        assert!(
            matches!(crate::upgrade::to_biff8(&input, OpenOptions::new()), Err(crate::package::Error::Reader(
            ReaderError::UnsupportedEncryption(EncryptionKind::LegacyXor(v)))) if v == version)
        );
    }
    let bytes = biff4_stream(&label(0, 0, b"data"));
    let limits = SourceLimits::builder()
        .max_input_bytes(bytes.len() - 1)
        .unwrap()
        .build()
        .unwrap();
    assert!(matches!(
        crate::upgrade::to_biff8(&bytes, OpenOptions::new().source_limits(limits)),
        Err(crate::package::Error::Reader(ReaderError::Limit {
            kind: LimitKind::InputBytes,
            ..
        }))
    ));
    for kind in [0x0009, 0x0209] {
        let mut input = bytes.clone();
        input[..2].copy_from_slice(&u16::to_le_bytes(kind));
        assert!(matches!(
            crate::upgrade::to_biff8(&input, OpenOptions::new()),
            Err(crate::package::Error::Reader(
                ReaderError::UnsupportedBiffVersion(_)
            ))
        ));
    }
    assert!(Package::new().unwrap().upgrade_to_biff8().is_err());
}

#[test]
fn ordinary_formulas_with_refn_or_arean_keep_their_caches() {
    let mut body = numeric_formula(BiffVersion::Biff4, 0, 0, 17.0, &[0x4c, 0, 0xc0, 1]);
    body.extend(numeric_formula(
        BiffVersion::Biff4,
        1,
        0,
        23.0,
        &[0x4d, 0, 0xc0, 1, 0xc0, 1, 1],
    ));
    let result = crate::upgrade::to_biff8(&biff4_stream(&body), OpenOptions::new()).unwrap();
    assert_eq!(result.report.formulas, 0);
    assert!(
        result.report.records.iter().any(|record| record.change
            == crate::upgrade::Change::FormulaText
            && record.count == 2)
    );
    let sheet = result
        .package
        .reader_ref()
        .unwrap()
        .xls_worksheet(0)
        .unwrap();
    for (row, cached) in [(0, 17.0), (1, 23.0)] {
        let cell = sheet.get_cell(row, 0).unwrap();
        assert!(cell.formula().is_none());
        assert_eq!(cell.value(), &CellValue::Float(cached));
    }
}

#[test]
fn upgraded_internal_and_shared_references_use_the_target_sheet_and_cell() {
    let version = BiffVersion::Biff5;
    // Internal address of the third catalog entry, with a macro sheet before it.
    let mut ref3d = vec![0x5a, 0xff, 0xff];
    ref3d.extend([0; 8]);
    ref3d.extend([2, 0, 2, 0, 0, 0, 0]);
    let mut formulas = numeric_formula(version, 0, 0, 7.0, &ref3d);
    let mut macro_ref = ref3d.clone();
    macro_ref[11..15].copy_from_slice(&[1, 0, 1, 0]);
    formulas.extend(numeric_formula(version, 0, 1, 19.0, &macro_ref));
    let anchor = [1, 1, 0, 1, 0];
    formulas.extend(numeric_formula(version, 1, 1, 7.0, &anchor));
    // B2:B3 shares a reference to the cell one column to the left.
    formulas.extend(record(
        0x04bc,
        &[1, 0, 2, 0, 1, 1, 0, 2, 4, 0, 0x4c, 0, 0xc0, 0xff],
    ));
    formulas.extend(numeric_formula(version, 2, 1, 8.0, &anchor));
    let source = compound_file(
        biff5_stream(
            &[],
            &[
                (0, b"First", biff5_worksheet(0x10, &formulas)),
                (1, b"Macro", biff5_worksheet(0x40, &[])),
                (0, b"Last", biff5_worksheet(0x10, &number(0, 0, 15, 7.0))),
            ],
        ),
        false,
    );
    let upgraded = crate::upgrade::to_biff8(&source, OpenOptions::new()).unwrap();
    assert_eq!(upgraded.report.formulas, 3);
    let sheet = upgraded
        .package
        .reader_ref()
        .unwrap()
        .xls_worksheet(0)
        .unwrap();
    assert!(
        sheet
            .get_cell(0, 0)
            .unwrap()
            .formula()
            .unwrap()
            .contains("Last")
    );
    assert!(sheet.get_cell(0, 1).unwrap().formula().is_none());
    assert_eq!(
        sheet.get_cell(0, 1).unwrap().value(),
        &CellValue::Float(19.0)
    );
    assert_eq!(sheet.get_cell(1, 1).unwrap().formula(), Some("=A2"));
    assert_eq!(sheet.get_cell(2, 1).unwrap().formula(), Some("=A3"));
}
