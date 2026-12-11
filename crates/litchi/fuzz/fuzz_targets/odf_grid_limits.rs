#![no_main]

mod generated;
use libfuzzer_sys::{
    arbitrary::{Arbitrary, Result, Unstructured},
    fuzz_target,
};
use litchi::{
    FileFormat,
    odf_common::{
        self, ResolvedReader, XmlStreamLimits,
        limits::{LimitKind, RawXmlLimitKind},
    },
    ods,
};
use soapberry_zip::office::StreamingArchiveWriter;
use std::fmt::Write as _;

#[derive(Debug)]
struct Grid {
    rows: usize,
    columns: usize,
    spans: usize,
    declarations: usize,
    text_length: usize,
}

impl<'a> Arbitrary<'a> for Grid {
    fn arbitrary(u: &mut Unstructured<'a>) -> Result<Self> {
        Ok(Self {
            rows: u.int_in_range(1..=12)?,
            columns: u.int_in_range(1..=10)?,
            spans: u.int_in_range(1..=6)?,
            declarations: u.int_in_range(1..=5)?,
            text_length: u.int_in_range(1..=48)?,
        })
    }
}

fn content(grid: &Grid) -> String {
    let mut xml = String::from(
        r#"<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" office:version="1.2""#,
    );
    for i in 0..grid.declarations {
        write!(xml, r#" xmlns:n{i}="urn:example:{i}" n{i}:label="{i}""#).unwrap();
    }
    write!(xml, r#"><office:body><office:spreadsheet><table:table table:name="Grid"><table:table-row table:number-rows-repeated="{}"><table:table-cell table:number-columns-repeated="{}" office:value-type="string"><text:p>"#, grid.rows, grid.columns).unwrap();
    for _ in 0..grid.spans {
        xml.push_str("<text:span>");
    }
    xml.push_str(&"x".repeat(grid.text_length));
    for _ in 0..grid.spans {
        xml.push_str("</text:span>");
    }
    xml.push_str("</text:p></table:table-cell></table:table-row></table:table></office:spreadsheet></office:body></office:document-content>");
    xml
}

fn scan(xml: &str, limits: XmlStreamLimits) -> std::result::Result<(), odf_common::Error> {
    let mut reader = ResolvedReader::from_xml_document(xml, limits)?;
    while reader.buffer_position() < xml.len() as u64 {
        reader.read_resolved_event()?;
    }
    reader.read_resolved_event()?;
    Ok(())
}

fuzz_target!(|grid: Grid| {
    let xml = content(&grid);
    let length = xml.len() as u64;
    let depth = 7 + grid.spans;
    let declarations = 3 + grid.declarations;
    let profile =
        |bytes, depth, attrs| XmlStreamLimits::new(bytes, depth, 256, attrs, 4096).unwrap();
    let exact = profile(length, depth, 128);
    scan(&xml, exact).unwrap();
    for (limits, kind) in [
        (profile(length - 1, depth, 128), RawXmlLimitKind::InputBytes),
        (profile(length, depth - 1, 128), RawXmlLimitKind::Depth),
        (
            profile(length, depth, declarations - 1),
            RawXmlLimitKind::Attributes,
        ),
        (
            exact
                .namespace_limits(64, declarations - 1, 64, 8192, 256, 1024)
                .unwrap(),
            RawXmlLimitKind::NamespaceDeclarations,
        ),
    ] {
        let error = scan(&xml, limits).unwrap_err();
        assert_eq!(error.limit_kind(), Some(LimitKind::RawXml(kind)));
    }

    let mut zip = StreamingArchiveWriter::new(Default::default());
    zip.write_stored(
        "mimetype",
        b"application/vnd.oasis.opendocument.spreadsheet",
    )
    .unwrap();
    zip.write_deflated("content.xml", xml.as_bytes()).unwrap();
    zip.write_deflated("META-INF/manifest.xml", br#"<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.2"><manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/><manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/></manifest:manifest>"#).unwrap();
    let bytes = zip.finish_to_bytes().unwrap();
    let package = ods::Package::from_bytes(&bytes).unwrap();
    let workbook = package.workbook().unwrap();
    let sheet = workbook.sheet("Grid").unwrap();
    assert_eq!(sheet.logical_row_count(), grid.rows);
    assert_eq!(sheet.logical_column_count(), grid.columns);
    generated::round_trip(&bytes, FileFormat::Ods, FileFormat::Xlsx);
});
