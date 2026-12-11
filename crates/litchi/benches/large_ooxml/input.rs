//! Generate populated main parts in linear time, outside the measured edit path.

use std::fmt::Write as _;
use std::io::{Cursor, Read as _, Write as _};

use litchi::FileFormat;
use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, ZipArchive, ZipWriter};

pub(super) const CELLS_PER_SHEET: usize = 10_000;
pub(super) const SHAPES_PER_SLIDE: usize = 1_000;

pub(super) fn generate(format: FileFormat, count: usize) -> Vec<u8> {
    let seed = if format == FileFormat::Pptx {
        let mut builder = litchi::pptx::builder::Builder::new().unwrap();
        let presentation = builder.presentation().unwrap();
        for _ in 0..count.div_ceil(SHAPES_PER_SLIDE) {
            presentation.add_slide().unwrap();
        }
        builder.build().unwrap().to_bytes().unwrap()
    } else if format == FileFormat::Xlsx {
        let workbook = litchi::xlsx::Package::new().unwrap();
        let mut edit = workbook.edit().unwrap();
        for i in 2..=count.div_ceil(CELLS_PER_SHEET) {
            edit.add(format!("Sheet{i}")).unwrap();
        }
        edit.commit().unwrap().into_package().to_bytes().unwrap()
    } else {
        litchi::create(format).unwrap().to_bytes().unwrap()
    };
    let mut source = ZipArchive::new(Cursor::new(seed)).unwrap();
    let mut out = ZipWriter::new(Cursor::new(Vec::new()));
    for i in 0..source.len() {
        let mut part = source.by_index(i).unwrap();
        let name = part.name().unwrap().into_owned();
        let slide = name
            .strip_prefix("ppt/slides/slide")
            .and_then(|name| name.strip_suffix(".xml"))
            .and_then(|index| index.parse::<usize>().ok());
        let worksheet = name
            .strip_prefix("xl/worksheets/sheet")
            .and_then(|name| name.strip_suffix(".xml"))
            .and_then(|index| index.parse::<usize>().ok());
        let xml = if name == "word/document.xml" {
            Some(document(count))
        } else if let Some(worksheet) = worksheet {
            let start = (worksheet - 1) * CELLS_PER_SHEET;
            Some(sheet(count.saturating_sub(start).min(CELLS_PER_SHEET)))
        } else if let Some(slide) = slide {
            let mut xml = String::new();
            part.read_to_string(&mut xml).unwrap();
            let start = (slide - 1) * SHAPES_PER_SLIDE;
            let insert = xml.find("</p:spTree>").expect("empty slide shape tree");
            xml.insert_str(insert, &shapes(start, count.min(start + SHAPES_PER_SLIDE)));
            Some(xml)
        } else {
            None
        };
        if let Some(xml) = xml {
            out.start_file(
                name,
                SimpleFileOptions::default().compression_method(CompressionMethod::Stored),
            )
            .unwrap();
            out.write_all(xml.as_bytes()).unwrap();
        } else {
            out.raw_copy_file(part).unwrap();
        }
    }
    out.finish().unwrap().into_inner()
}

fn document(count: usize) -> String {
    let mut xml = String::from(
        r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>"#,
    );
    for i in 1..=count {
        write!(xml, "<w:p><w:r><w:t>Paragraph {i} holds recurring body text for searching, editing and publishing.</w:t></w:r></w:p>").unwrap();
    }
    xml.push_str("<w:sectPr/></w:body></w:document>");
    xml
}

fn sheet(count: usize) -> String {
    let mut xml = String::from(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>"#,
    );
    for i in 1..=count {
        write!(xml, r#"<row r="{i}"><c r="A{i}" t="inlineStr"><is><t>Cell {i} holds recurring worksheet text for searching and editing.</t></is></c></row>"#).unwrap();
    }
    xml.push_str("</sheetData></worksheet>");
    xml
}

fn shapes(start: usize, end: usize) -> String {
    let mut xml = String::new();
    for i in start..end {
        let id = i - start + 2;
        write!(xml, r#"<p:sp><p:nvSpPr><p:cNvPr id="{id}" name="Shape {i}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Shape {i} holds ordinary slide text.</a:t></a:r></a:p></p:txBody></p:sp>"#).unwrap();
    }
    xml
}
