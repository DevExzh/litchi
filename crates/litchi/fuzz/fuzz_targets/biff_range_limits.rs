#![no_main]

//! Excel workbooks whose MULRK, MULBLANK and ROW records declare cell ranges
//! that disagree with the cells they carry, opened through the format reader
//! and the facade contract.

#[path = "../../../soapberry-zip/fuzz/fuzz_targets/structure/budget.rs"]
mod budget;
#[path = "structure/contract.rs"]
mod contract;

use libfuzzer_sys::{
    arbitrary::{Result, Unstructured},
    fuzz_target,
};
use litchi::{
    FileFormat, OpenOptions,
    cfb::{OleFile, OleFileLimits, OleWriter},
};
use std::io::Cursor;

#[global_allocator]
static ALLOCATOR: budget::Counting = budget::Counting;

fn record(out: &mut Vec<u8>, kind: u16, data: &[u8]) {
    out.extend_from_slice(&kind.to_le_bytes());
    out.extend_from_slice(&(data.len() as u16).to_le_bytes());
    out.extend_from_slice(data);
}

fn biff_ranges(u: &mut Unstructured<'_>) -> Result<()> {
    let mut builder = litchi::xls::Builder::new();
    let sheet = builder.add_worksheet("Sheet1").unwrap();
    builder.write_number(sheet, 0, 0, 1.0).unwrap();
    let original = builder.build().unwrap().to_bytes().unwrap();
    let mut source = OleFile::open(Cursor::new(original), OleFileLimits::default()).unwrap();
    let stream = source.open_stream(&["Workbook"]).unwrap();
    // The last EOF closes the only worksheet; records inserted before it
    // leave every substream offset in the globals unchanged.
    let mut at = 0;
    let mut last_eof = None;
    while at + 4 <= stream.len() {
        let kind = u16::from_le_bytes([stream[at], stream[at + 1]]);
        let length = usize::from(u16::from_le_bytes([stream[at + 2], stream[at + 3]]));
        if kind == 0x000a {
            last_eof = Some(at);
        }
        at += 4 + length;
    }
    let eof = last_eof.unwrap();
    let mut inserted = Vec::new();
    for _ in 0..u.int_in_range(1..=4)? {
        let row: u16 = *u.choose(&[1, 2, 0x3fff, 0xfffe, 0xffff])?;
        let first: u16 = *u.choose(&[0, 1, 200, 254, 255, 256, 0x3fff, 0xffff])?;
        let declared_last: u16 = *u.choose(&[0, 1, 255, 256, 0x3fff, 0xfffe, 0xffff])?;
        // The number of repeated items may agree with the declared range or not.
        let items = if u.arbitrary()? {
            usize::from(declared_last.saturating_sub(first)) + 1
        } else {
            u.int_in_range(0..=300usize)?
        };
        let rk = u.arbitrary::<bool>()?;
        let width = if rk { 6 } else { 2 };
        let items = items.min((8224 - 6) / width);
        let mut data = Vec::new();
        data.extend_from_slice(&row.to_le_bytes());
        data.extend_from_slice(&first.to_le_bytes());
        for i in 0..items {
            data.extend_from_slice(&15u16.to_le_bytes());
            if rk {
                data.extend_from_slice(&(((i as u32) << 2) | 2).to_le_bytes());
            }
        }
        data.extend_from_slice(&declared_last.to_le_bytes());
        record(&mut inserted, if rk { 0x00bd } else { 0x00be }, &data);
        if u.arbitrary()? {
            // A ROW record claiming the same row with the declared range.
            let mut row_data = Vec::new();
            row_data.extend_from_slice(&row.to_le_bytes());
            row_data.extend_from_slice(&first.to_le_bytes());
            row_data.extend_from_slice(&declared_last.wrapping_add(1).to_le_bytes());
            row_data.extend_from_slice(&[0x2c, 0x01, 0, 0, 0, 0, 0, 1, 0x0f, 0]);
            record(&mut inserted, 0x0208, &row_data);
        }
    }
    let mut workbook = stream[..eof].to_vec();
    workbook.extend_from_slice(&inserted);
    workbook.extend_from_slice(&stream[eof..]);
    let mut writer = OleWriter::new();
    writer.create_stream_owned(&["Workbook"], workbook).unwrap();
    let mut output = Cursor::new(Vec::new());
    writer.write_to(&mut output).unwrap();
    let bytes = output.into_inner();
    let _ = contract::format_reader(&bytes, FileFormat::Xls);
    contract::facade(&bytes, &OpenOptions::new(), FileFormat::Xlsx);
    Ok(())
}

fuzz_target!(|data: &[u8]| {
    let mut u = Unstructured::new(data);
    budget::within(512 << 20, "cell ranges", || {
        let _ = biff_ranges(&mut u);
    });
});
