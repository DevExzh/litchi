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
    references: usize,
}

impl<'a> Arbitrary<'a> for Grid {
    fn arbitrary(u: &mut Unstructured<'a>) -> Result<Self> {
        Ok(Self {
            rows: u.int_in_range(1..=12)?,
            columns: u.int_in_range(1..=10)?,
            spans: u.int_in_range(1..=6)?,
            declarations: u.int_in_range(1..=5)?,
            references: u.int_in_range(1..=48)?,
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
    xml.push_str(&"&amp;".repeat(grid.references));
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
    let attributes = 8 + 2 * grid.declarations;
    // Each open element has a matching end. Each character reference and EOF
    // consumes one additional event.
    let events = 2 * depth + grid.references + 1;
    let profile = |bytes, depth, events, attrs, decls| {
        XmlStreamLimits::new(bytes, depth, events, attrs, 4096)
            .unwrap()
            .namespace_limits(64, decls, 64, 8192, 256, 1024)
            .unwrap()
    };
    scan(
        &xml,
        profile(length, depth, events, attributes, declarations),
    )
    .unwrap();
    for (limits, kind, maximum) in [
        (
            profile(length - 1, depth, events, attributes, declarations),
            RawXmlLimitKind::InputBytes,
            length - 1,
        ),
        (
            profile(length, depth - 1, events, attributes, declarations),
            RawXmlLimitKind::Depth,
            (depth - 1) as u64,
        ),
        (
            profile(length, depth, events - 1, attributes, declarations),
            RawXmlLimitKind::Events,
            (events - 1) as u64,
        ),
        (
            profile(length, depth, events, attributes - 1, declarations),
            RawXmlLimitKind::Attributes,
            (attributes - 1) as u64,
        ),
        (
            profile(length, depth, events, attributes, declarations - 1),
            RawXmlLimitKind::NamespaceDeclarations,
            (declarations - 1) as u64,
        ),
    ] {
        let error = scan(&xml, limits).unwrap_err();
        assert!(
            matches!(error, odf_common::Error::Limit { kind: LimitKind::RawXml(actual_kind), observed, maximum: cap }
            if actual_kind == kind && cap == maximum && observed == cap + 1),
            "{error:?}"
        );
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
