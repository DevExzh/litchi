//! Generate ordinary deflated worksheets outside the timed operations.

use std::io::{Cursor, Write};

use litchi::xlsx::Package;
use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, ZipArchive, ZipWriter};

use super::workload::{COLUMNS, sheet_size};

pub fn generate(count: usize) -> Vec<u8> {
    generate_with_sheet_size(count, sheet_size(count))
}

pub fn generate_with_sheet_size(count: usize, per_sheet: usize) -> Vec<u8> {
    let base = Package::new().unwrap();
    let mut edit = base.edit().unwrap();
    for sheet in 2..=count.div_ceil(per_sheet) {
        edit.add(format!("Sheet{sheet}")).unwrap();
    }
    let seed = edit.commit().unwrap().into_package().to_bytes().unwrap();
    let mut source = ZipArchive::new(Cursor::new(seed)).unwrap();
    let mut out = ZipWriter::new(Cursor::new(Vec::new()));
    for i in 0..source.len() {
        let part = source.by_index(i).unwrap();
        let name = part.name().unwrap();
        let Some(sheet) = name
            .strip_prefix("xl/worksheets/sheet")
            .and_then(|n| n.strip_suffix(".xml"))
            .and_then(|n| n.parse::<usize>().ok())
        else {
            out.raw_copy_file(part).unwrap();
            continue;
        };
        let start = (sheet - 1) * per_sheet;
        let end = count.min(start + per_sheet);
        out.start_file(
            name,
            SimpleFileOptions::default().compression_method(CompressionMethod::Deflated),
        )
        .unwrap();
        let mut xml = std::io::BufWriter::new(&mut out);
        xml.write_all(br#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>"#).unwrap();
        for (row, first) in (start..end).step_by(COLUMNS).enumerate() {
            let row = row + 1;
            write!(xml, r#"<row r="{row}">"#).unwrap();
            for index in first..end.min(first + COLUMNS) {
                let column = char::from(b'A' + (index - first) as u8);
                write!(xml, r#"<c r="{column}{row}"><v>{index}</v></c>"#).unwrap();
            }
            xml.write_all(b"</row>").unwrap();
        }
        xml.write_all(b"</sheetData></worksheet>").unwrap();
        xml.flush().unwrap();
    }
    out.finish().unwrap().into_inner()
}
