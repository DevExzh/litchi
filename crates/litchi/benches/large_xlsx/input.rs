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
    workbook(count, per_sheet, COLUMNS, 0, false)
}

pub fn producer_workbook(count: usize, columns: usize, distinct_strings: bool) -> Vec<u8> {
    let items = if distinct_strings {
        count.div_ceil(columns.max(2))
    } else {
        1
    };
    workbook(count, count, columns, items, false)
}

pub fn styled_workbook(count: usize) -> Vec<u8> {
    workbook(count, count, COLUMNS, 1, true)
}

fn workbook(
    count: usize,
    per_sheet: usize,
    columns: usize,
    shared_items: usize,
    styled: bool,
) -> Vec<u8> {
    let style = if styled { r#" s="0""# } else { "" };
    let producer = shared_items > 0;
    let base = Package::new().unwrap();
    let mut edit = base.edit().unwrap();
    for sheet in 2..=count.div_ceil(per_sheet) {
        edit.add(format!("Sheet{sheet}")).unwrap();
    }
    let mut package = edit.commit().unwrap().into_package();
    if producer {
        use litchi::opc::{BlobPart, PackURI, TargetMode, constants};
        let mut opc = package.into_plain_opc();
        let refs = if columns == 1 {
            count.div_ceil(2)
        } else {
            count.div_ceil(columns)
        };
        use std::fmt::Write as _;
        let mut table = format!(
            r#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="{refs}" uniqueCount="{shared_items}">"#
        );
        if shared_items == 1 {
            table.push_str("<si><t>Sales</t></si>");
        } else {
            for id in 0..shared_items {
                write!(table, "<si><t>Sales {id}</t></si>").unwrap();
            }
        }
        table.push_str("</sst>");
        opc.try_add_part(Box::new(BlobPart::new(
            PackURI::new("/xl/sharedStrings.xml").unwrap(),
            constants::content_type::SML_SHARED_STRINGS.to_owned(),
            table.into_bytes(),
        )))
        .unwrap();
        opc.get_part_mut(&PackURI::new("/xl/workbook.xml").unwrap())
            .unwrap()
            .rels_mut()
            .try_add_relationship(
                constants::relationship_type::SHARED_STRINGS.into(),
                "sharedStrings.xml".into(),
                "rIdShared".into(),
                TargetMode::Internal,
            )
            .unwrap();
        package = Package::from_opc(opc).unwrap();
    }
    let seed = package.to_bytes().unwrap();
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
            let last_column = char::from(b'A' + (columns - 1) as u8);
            xml.write_all(br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#)
                .unwrap();
            xml.write_all(b"\r\n").unwrap();
            write!(xml, r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac" mc:Ignorable="x14ac"><dimension ref="A1:{last_column}{}"/><sheetViews><sheetView workbookViewId="0"><selection activeCell="A1" sqref="A1"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="15" x14ac:dyDescent="0.25"/><cols><col min="1" max="{columns}" width="12" customWidth="1"/></cols><sheetData>"#, count.div_ceil(columns)).unwrap();
        } else {
            xml.write_all(br#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>"#).unwrap();
        }
        for (row, first) in (start..end).step_by(columns).enumerate() {
            let row = row + 1;
            if producer {
                write!(xml, r#"<row r="{row}" spans="1:{columns}" ht="15" customHeight="1" x14ac:dyDescent="0.25">"#).unwrap();
            } else {
                write!(xml, r#"<row r="{row}">"#).unwrap();
            }
            for index in first..end.min(first + columns) {
                let column = char::from(b'A' + (index - first) as u8);
                if producer && index == first && (columns != 1 || row % 2 == 1) {
                    let id = (index / columns.max(2)) % shared_items;
                    write!(xml, r#"<c r="A{row}"{style} t="s"><v>{id}</v></c>"#).unwrap();
                } else {
                    write!(xml, r#"<c r="{column}{row}"{style}><v>{index}</v></c>"#).unwrap();
                }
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
