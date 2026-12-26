//! Worksheet pivot report selection and recovery on Excel's XML and binary twins.
#![cfg(all(feature = "xlsb", feature = "xlsx"))]

use litchi_ops::{OpenOptions, SourceMode};
use litchi_xlsb::raw::{Encoder, Limits, Records, kind};
use std::io::{Cursor, Read, Write};
use zip::{ZipArchive, ZipWriter, write::SimpleFileOptions};

fn workbook(ext: &str, mutate: impl Fn(&str, &mut Vec<u8>)) -> Vec<u8> {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join(format!(
        "../../test-data/microsoft-office/excel/excel-pivot-controls.{ext}"
    ));
    let mut source = ZipArchive::new(std::fs::File::open(path).unwrap()).unwrap();
    let mut out = ZipWriter::new(Cursor::new(Vec::new()));
    let stored = SimpleFileOptions::default().compression_method(zip::CompressionMethod::Stored);
    for i in 0..source.len() {
        let mut part = source.by_index(i).unwrap();
        let mut data = Vec::new();
        part.read_to_end(&mut data).unwrap();
        let name = part.name().unwrap();
        mutate(&name, &mut data);
        out.start_file(name, stored).unwrap();
        out.write_all(&data).unwrap();
    }
    out.finish().unwrap().into_inner()
}

const CACHE: &str = "xl/pivotCache/pivotCacheDefinition1.bin";
const TABLE: &str = "xl/pivotTables/pivotTable1.bin";
const FIRST: &str = "/sheet[2]/pivottable[1]";

fn expand_binary(name: &str, bytes: &mut Vec<u8>, width: usize, count: u32) {
    if !matches!(name, CACHE | TABLE) {
        return;
    }
    let mut out = Encoder::new(Vec::new(), Limits::DEFAULT);
    for record in Records::new(bytes, Limits::DEFAULT) {
        let record = record.unwrap();
        let mut p = record.payload().to_vec();
        if record.kind() == kind::BEGIN_PCD_FIELD && p[24..].starts_with(b"R\0e\0g\0") {
            p.truncate(20);
            Encoder::new(&mut p, Limits::DEFAULT)
                .write_wide_string(&"X".repeat(width))
                .unwrap();
        } else if record.kind() == kind::BEGIN_ISXVD_RWS {
            p = count.to_le_bytes().to_vec();
            for _ in 0..count {
                p.extend_from_slice(&1u32.to_le_bytes());
            }
        }
        out.write_record(record.kind(), &p).unwrap();
    }
    *bytes = out.finish();
}

fn assert_binding(bytes: Vec<u8>, mode: SourceMode) {
    let file = litchi_ops::open_bytes_with(bytes, &OpenOptions::new().source_mode(mode)).unwrap();
    let mut nodes = file.query("pivot").unwrap();
    let node = nodes.next().unwrap().unwrap();
    assert_eq!(node.positional_path().to_string(), FIRST);
    let props: Vec<_> = file
        .get(FIRST)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .map(|p| (p.key().to_string(), p.value().to_string()))
        .collect();
    assert_eq!(
        props,
        [
            ("name", "PivotTable1"),
            ("cacheId", "1"),
            ("ref", "A3:C6"),
            ("location", "A3:C6")
        ]
        .map(|(k, v)| (k.to_string(), v.to_string()))
    );
}

#[test]
fn oversized_axis_keeps_the_binding() {
    let bytes = workbook("xlsb", |name, bytes| expand_binary(name, bytes, 4096, 8193));
    for mode in [SourceMode::Auto, SourceMode::Eager] {
        assert_binding(bytes.clone(), mode);
    }
}

#[test]
fn unreadable_cache_keeps_the_binding() {
    for (ext, cache) in [
        ("xlsb", CACHE),
        ("xlsx", "xl/pivotCache/pivotCacheDefinition1.xml"),
    ] {
        let mut bytes = workbook(ext, |_, _| {});
        let offset = ZipArchive::new(Cursor::new(&bytes))
            .unwrap()
            .by_name(cache)
            .unwrap()
            .data_start()
            .unwrap();
        bytes[usize::try_from(offset).unwrap() + 32] ^= 1;
        assert_binding(bytes, SourceMode::Auto);
    }
}

fn expanded_views(ext: &str, count: usize, more_sheets: bool, width: usize) -> Vec<u8> {
    workbook(ext, |name, data| {
        if name.ends_with(".bin") {
            expand_binary(name, data, width, 6000);
        } else if name.ends_with("pivotCacheDefinition1.xml") {
            *data = String::from_utf8_lossy(data)
                .replace(
                    "name=\"Region\"",
                    &format!("name=\"{}\"", "X".repeat(width)),
                )
                .into_bytes();
        } else if name.ends_with("pivotTable1.xml") {
            *data = String::from_utf8_lossy(data)
                .replace(
                    "<pivotField axis=\"axisRow\"",
                    &format!(
                        "<pivotField name=\"{}\" axis=\"axisRow\"",
                        "X".repeat(width)
                    ),
                )
                .replace(
                    "<rowFields count=\"1\"><field x=\"1\"/></rowFields>",
                    &format!(
                        "<rowFields count=\"6000\">{}</rowFields>",
                        "<field x=\"1\"/>".repeat(6000)
                    ),
                )
                .into_bytes();
        } else if name.starts_with("xl/worksheets/_rels/sheet1.")
            || (more_sheets && name.starts_with("xl/worksheets/_rels/sheet2."))
        {
            let suffix = if ext == "xlsb" { "bin" } else { "xml" };
            let start = if name.contains("sheet1.") { 1 } else { 0 };
            let mut extra = String::new();
            for i in start..count {
                use std::fmt::Write;
                write!(extra, r#"<Relationship Id="pivot{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable" Target="../pivotTables/pivotTable1.{suffix}"/>"#).unwrap();
            }
            *data = String::from_utf8_lossy(data)
                .replace("</Relationships>", &format!("{extra}</Relationships>"))
                .into_bytes();
        }
    })
}

// Each view requests over 11 MiB of repeated row labels.
fn check_reports(file: &litchi_ops::File) {
    for _ in 0..2 {
        let mut projected = Vec::new();
        for node in file.query("pivot").unwrap() {
            let node = node.unwrap();
            let mut props = node.view().format().unwrap();
            assert!(props.any(|p| p.key() == "name"));
            projected.push(props.any(|p| p.key() == "rows"));
        }
        assert_eq!(projected, [true, true, false, false]);
    }
}

#[test]
fn label_budget_spans_views_of_a_worksheet() {
    for ext in ["xlsx", "xlsb"] {
        let file = litchi_ops::open_bytes(expanded_views(ext, 4, false, 2048)).unwrap();
        check_reports(&file);
    }
}

#[test]
fn definition_reads_share_the_worksheet_label_budget() {
    let bytes = expanded_views("xlsx", 4, false, 2048);
    let package = litchi_xlsx::Package::from_bytes(&bytes).unwrap();
    let sheet = package.workbook().sheet("Sheet2").unwrap().unwrap();
    let tables = sheet.pivot_tables().unwrap();
    assert_eq!(tables.len(), 4);
    assert_eq!(tables[0].row_fields.len(), 6000);
    assert!(tables[3].row_fields.is_empty());
    assert_eq!(tables[3].location_ref, "A3:C6");
}
