#![no_main]

mod generated;
use libfuzzer_sys::{
    arbitrary::{Arbitrary, Result, Unstructured},
    fuzz_target,
};
use litchi::{
    FileFormat,
    cfb::{OleError, OleFile, OleFileLimits, OleWriter},
    xls,
};
use litchi_core::source::OwnedSource;
use std::{io::Cursor, sync::Arc};

#[derive(Debug)]
struct WorkbookShape {
    sheets: usize,
    columns: u16,
    rows: u32,
    storages: usize,
    stream_sizes: [u16; 3],
    value: i16,
}

impl<'a> Arbitrary<'a> for WorkbookShape {
    fn arbitrary(u: &mut Unstructured<'a>) -> Result<Self> {
        Ok(Self {
            sheets: u.int_in_range(2..=4)?,
            columns: u.int_in_range(1..=12)?,
            rows: u.int_in_range(1..=5)?,
            storages: u.int_in_range(1..=3)?,
            stream_sizes: u.arbitrary()?,
            value: u.arbitrary()?,
        })
    }
}

fn package(shape: &WorkbookShape) -> (Vec<u8>, usize) {
    let mut workbook = xls::Builder::new();
    for i in 0..shape.sheets {
        let sheet = workbook.add_worksheet(&format!("Sheet{}", i + 1)).unwrap();
        for row in 0..shape.rows {
            for column in 0..shape.columns {
                workbook
                    .write_number(sheet, row, column, f64::from(shape.value))
                    .unwrap();
            }
        }
    }
    let original = workbook.build().unwrap().to_bytes().unwrap();
    let mut source = OleFile::open(Cursor::new(original), OleFileLimits::default()).unwrap();
    let stream = source.open_stream(&["Workbook"]).unwrap();
    // The builder emits the workbook globals followed by the worksheet substreams.
    // Count the frames through each EOF independently of the cell cursor.
    let mut records = litchi_biff::Records::new(&stream, Default::default()).unwrap();
    let mut through_eof = || {
        records
            .position(|record| record.unwrap().kind().get() == 0x000a)
            .unwrap()
            + 1
    };
    let _globals = through_eof();
    let worksheet_records = through_eof();
    let mut writer = OleWriter::new();
    writer.create_stream_owned(&["Workbook"], stream).unwrap();
    let names = ["Notes", "Index", "Section"];
    for i in 0..shape.storages {
        writer.create_storage(&names[..=i]).unwrap();
        let mut path = names[..=i].to_vec();
        path.push("Contents");
        // Exercise empty, short, multi-sector, and ordinary 4 KiB streams.
        let length = usize::from(shape.stream_sizes[i]) % 8193;
        writer
            .create_stream_owned(&path, vec![b'A' + i as u8; length])
            .unwrap();
    }
    let mut output = Cursor::new(Vec::new());
    writer.write_to(&mut output).unwrap();
    (output.into_inner(), worksheet_records)
}

fuzz_target!(|shape: WorkbookShape| {
    let (bytes, records) = package(&shape);
    for limits in [
        OleFileLimits::default()
            .with_max_directory_bytes(1)
            .unwrap(),
        OleFileLimits::default()
            .with_max_allocation_table_bytes(1)
            .unwrap(),
    ] {
        assert!(matches!(OleFile::open(Cursor::new(&bytes), limits),
            Err(OleError::LimitExceeded { observed, maximum, .. }) if observed > maximum));
    }
    let source = Arc::new(OwnedSource::new(bytes.clone()));
    let read_options = |sheets, scan_records| {
        xls::SourceBackedOptions::new().limits(
            xls::SourceBackedLimits::default()
                .with_max_sheet_count(sheets)
                .with_max_worksheet_scan_records(scan_records),
        )
    };
    assert!(
        matches!(xls::SourceBackedWorkbook::from_read_at_with_options(source.clone(), read_options(shape.sheets-1, records)),
        Err(xls::SourceBackedError::ResourceLimit { observed, maximum, .. }) if observed > maximum)
    );
    let workbook = xls::SourceBackedWorkbook::from_read_at_with_options(
        source.clone(),
        read_options(shape.sheets, records),
    )
    .unwrap();
    assert_eq!(workbook.sheet_count().unwrap(), shape.sheets);
    let sheet = workbook.worksheet(0).unwrap().unwrap();
    let count = sheet
        .cell_cursor()
        .unwrap()
        .unwrap()
        .collect::<std::result::Result<Vec<_>, _>>()
        .unwrap()
        .len();
    assert_eq!(count, shape.rows as usize * usize::from(shape.columns));

    let small_scan = read_options(shape.sheets, records - 1);
    let limited = xls::SourceBackedWorkbook::from_read_at_with_options(source, small_scan).unwrap();
    let limited_sheet = limited.worksheet(0).unwrap().unwrap();
    let read = limited_sheet
        .cell_cursor()
        .and_then(|cursor| cursor.unwrap().try_for_each(|cell| cell.map(|_| ())));
    assert!(
        matches!(read, Err(xls::SourceBackedError::ResourceLimit { resource: "worksheet scan records", observed, maximum }) if observed == records as u64 && observed == maximum + 1)
    );
    generated::round_trip(&bytes, FileFormat::Xls, FileFormat::Xlsx);
});
