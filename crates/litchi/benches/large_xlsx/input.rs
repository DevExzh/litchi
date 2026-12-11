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
    workbook(count, per_sheet, false)
}

pub fn producer_workbook(count: usize) -> Vec<u8> {
    workbook(count, count, true)
}

fn workbook(count: usize, per_sheet: usize, producer: bool) -> Vec<u8> {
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
        if producer {
            xml.write_all(br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#)
                .unwrap();
            xml.write_all(b"\r\n").unwrap();
            write!(xml, r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac" mc:Ignorable="x14ac"><dimension ref="A1:J{}"/><sheetViews><sheetView workbookViewId="0"><selection activeCell="A1" sqref="A1"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="15" x14ac:dyDescent="0.25"/><cols><col min="1" max="10" width="12" customWidth="1"/></cols><sheetData>"#, count.div_ceil(COLUMNS)).unwrap();
        } else {
            xml.write_all(br#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>"#).unwrap();
        }
        for (row, first) in (start..end).step_by(COLUMNS).enumerate() {
            let row = row + 1;
            if producer {
                write!(xml, r#"<row r="{row}" spans="1:10" ht="15" customHeight="1" x14ac:dyDescent="0.25">"#).unwrap();
            } else {
                write!(xml, r#"<row r="{row}">"#).unwrap();
            }
            for index in first..end.min(first + COLUMNS) {
                let column = char::from(b'A' + (index - first) as u8);
                write!(xml, r#"<c r="{column}{row}"><v>{index}</v></c>"#).unwrap();
            }
            xml.write_all(b"</row>").unwrap();
        }
        xml.write_all(b"</sheetData>").unwrap();
        if producer {
            xml.write_all(br#"<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>"#).unwrap();
        }
        xml.write_all(b"</worksheet>").unwrap();
        xml.flush().unwrap();
    }
    out.finish().unwrap().into_inner()
}
