//! A worksheet whose used range reaches far past its few stored cells: the
//! automatic text layout writes it sparsely, one line per non-empty cell,
//! the dense layout is refused as a typed limit before anything the size of
//! the range is allocated, and the text view, which writes only stored
//! cells, still works.
#![cfg(all(
    feature = "xlsx",
    feature = "xlsb",
    feature = "ods",
    feature = "conversion"
))]

use std::io::{Cursor, Write};

use litchi_core::text_output::{SheetTextLayout, TextOutputLimitKind, TextOutputOptions};
use litchi_ops::view::Mode;
use litchi_ops::{Code, open_bytes};

fn package(members: &[(&str, &str)]) -> Vec<u8> {
    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options =
        zip::write::SimpleFileOptions::default().compression_method(zip::CompressionMethod::Stored);
    for (name, text) in members {
        writer.start_file(*name, options).unwrap();
        writer.write_all(text.as_bytes()).unwrap();
    }
    writer.finish().unwrap().into_inner()
}

/// An XLSX workbook with one sheet holding `cells`, given as
/// `(reference, row, text)`.
fn xlsx(cells: &[(&str, u32, &str)]) -> Vec<u8> {
    let mut rows = String::new();
    let mut open_row = None;
    for (reference, row, text) in cells {
        if open_row != Some(*row) {
            if open_row.is_some() {
                rows.push_str("</row>");
            }
            rows.push_str(&format!(r#"<row r="{row}">"#));
            open_row = Some(*row);
        }
        rows.push_str(&format!(
            r#"<c r="{reference}" t="inlineStr"><is><t>{text}</t></is></c>"#
        ));
    }
    if open_row.is_some() {
        rows.push_str("</row>");
    }
    let sheet = format!(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>{rows}</sheetData></worksheet>"#
    );
    package(&[
        (
            "[Content_Types].xml",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>"#,
        ),
        (
            "_rels/.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>"#,
        ),
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Far" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        ("xl/worksheets/sheet1.xml", &sheet),
    ])
}

/// An ODS spreadsheet whose last row and column hold the only value.
fn far_ods() -> Vec<u8> {
    let content = r#"<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" office:version="1.2"><office:body><office:spreadsheet><table:table table:name="Far"><table:table-row table:number-rows-repeated="1048575"><table:table-cell table:number-columns-repeated="16384"/></table:table-row><table:table-row><table:table-cell table:number-columns-repeated="16383"/><table:table-cell office:value-type="string"><text:p>z</text:p></table:table-cell></table:table-row></table:table></office:spreadsheet></office:body></office:document-content>"#;
    package(&[
        ("mimetype", "application/vnd.oasis.opendocument.spreadsheet"),
        (
            "META-INF/manifest.xml",
            r#"<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.2"><manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/><manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/></manifest:manifest>"#,
        ),
        ("content.xml", content),
    ])
}

fn assert_sparse_and_dense_refused(bytes: Vec<u8>, sparse: &str) {
    let file = open_bytes(bytes).unwrap();
    assert_eq!(file.text().unwrap(), sparse);
    let mut output = Vec::new();
    let dense = TextOutputOptions::default().with_sheet_layout(SheetTextLayout::Dense);
    let error = file.text_to(&mut output, dense).unwrap_err();
    assert_eq!(
        error.limit().map(|limit| limit.kind()),
        Some(TextOutputLimitKind::Cells),
        "{error}"
    );
    assert!(output.is_empty());
    let view = file.view(Mode::Text).unwrap();
    assert!(view.contains('z'), "{view}");
}

#[test]
fn a_far_cell_reads_as_sparse_xlsx_text() {
    assert_sparse_and_dense_refused(
        xlsx(&[("XFD1048576", 1_048_576, "z")]),
        "'Far'!XFD1048576\tz\n",
    );
    assert_sparse_and_dense_refused(
        xlsx(&[("A1", 1, "a"), ("XFD1048576", 1_048_576, "z")]),
        "'Far'!A1\ta\n'Far'!XFD1048576\tz\n",
    );
}

#[test]
fn a_far_cell_reads_as_sparse_xlsb_text() {
    let source = open_bytes(xlsx(&[("XFD1048576", 1_048_576, "z")])).unwrap();
    let xlsb = source
        .convert_to(litchi_core::FileFormat::Xlsb)
        .unwrap()
        .output;
    assert_sparse_and_dense_refused(xlsb, "'Far'!XFD1048576\tz\n");
}

#[test]
fn a_far_cell_refuses_ods_text_as_a_typed_limit() {
    let file = open_bytes(far_ods()).unwrap();
    let error = file.text().unwrap_err();
    assert_eq!(error.code(), Code::LimitExceeded, "{error}");
    assert!(error.message().contains("\"Far\""), "{error}");
    assert!(file.view(Mode::Text).unwrap().contains('z'));
}

/// Within the limit the dense layout is unchanged: every row from the first
/// to the last used one, every column from A to the last used one.
#[test]
fn dense_text_within_the_limit_keeps_its_layout() {
    let bytes = xlsx(&[("A1", 1, "a"), ("C3", 3, "c")]);
    assert_eq!(
        open_bytes(bytes.clone()).unwrap().text().unwrap(),
        "a\t\t\n\t\t\n\t\tc\n"
    );
    let xlsb = open_bytes(bytes)
        .unwrap()
        .convert_to(litchi_core::FileFormat::Xlsb)
        .unwrap()
        .output;
    assert_eq!(
        open_bytes(xlsb).unwrap().text().unwrap(),
        "a\t\t\n\t\t\n\t\tc\n"
    );
}
