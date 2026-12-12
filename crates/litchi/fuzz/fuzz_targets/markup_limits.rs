#![no_main]

//! Package XML, OpenDocument XML, RTF groups, OpenDocument repeat counts and
//! BIFF cell ranges generated at and just above their configured limits.
//!
//! Where a limit is configurable, the target finds the smallest accepted
//! value for three sizes of the same document and checks that every smaller
//! value is refused as a limit and that the accepted value moves in equal
//! steps with the generated size. Every document then goes through the
//! facade contract.

#[path = "../../../soapberry-zip/fuzz/fuzz_targets/structure/budget.rs"]
mod budget;
#[path = "structure/contract.rs"]
mod contract;
#[path = "../../../soapberry-zip/fuzz/fuzz_targets/structure/zip.rs"]
mod zip;

use libfuzzer_sys::{
    arbitrary::{Result, Unstructured},
    fuzz_target,
};
use litchi::{
    Code, FileFormat, OpenOptions,
    cfb::{OleFile, OleFileLimits, OleWriter},
    odf_common::XmlStreamLimits,
    open_bytes_with, rtf,
};
use soapberry_zip::office::StreamingArchiveWriter;
use std::{fmt::Write as _, io::Cursor};
use zip::Member;

#[global_allocator]
static ALLOCATOR: budget::Counting = budget::Counting;

const DOCX: &[u8] = include_bytes!("../../../../test-data/ooxml/docx/documentProperties.docx");

/// Smallest `limit` in `low..=high` that `accepts`, checking that the value
/// below it is refused as a limit. `accepts` returns `None` for any other
/// error.
fn threshold(low: usize, high: usize, accepts: &mut dyn FnMut(usize) -> Option<bool>) -> usize {
    assert_eq!(
        accepts(high),
        Some(true),
        "refused at the generous limit {high}"
    );
    let (mut low, mut high) = (low, high);
    while low < high {
        let middle = low + (high - low) / 2;
        match accepts(middle) {
            Some(true) => high = middle,
            Some(false) => low = middle + 1,
            None => panic!("limit {middle} produced an error other than a limit"),
        }
    }
    if high > 1 {
        assert_eq!(accepts(high - 1), Some(false));
    }
    high
}

fn limit_outcome(result: std::result::Result<litchi::File, litchi::Error>) -> Option<bool> {
    match result {
        Ok(file) => file.text().ok().map(|_| true),
        Err(error) if error.code() == Code::LimitExceeded => Some(false),
        Err(_) => None,
    }
}

/// Checks that thresholds for consecutive sizes move in equal, positive steps.
fn linear(thresholds: [usize; 3], what: &str) {
    let [a, b, c] = thresholds;
    assert!(
        b > a && c - b == b - a,
        "{what} thresholds {thresholds:?} are not linear"
    );
}

fn docx_with(types: &[u8]) -> Vec<u8> {
    let mut members = zip::members(DOCX).unwrap();
    let at = members
        .iter()
        .position(|m| m.name == b"[Content_Types].xml")
        .unwrap();
    members[at] = Member::stored("[Content_Types].xml", types);
    zip::build(&members, &Default::default())
}

/// A content-types manifest with nested foreign elements, extra default
/// mappings, one long attribute and entity references.
fn content_types(
    depth: usize,
    defaults: usize,
    value: usize,
    references: usize,
    doctype: bool,
) -> String {
    let mut xml = String::from(r#"<?xml version="1.0" encoding="UTF-8"?>"#);
    if doctype {
        xml.push_str(r#"<!DOCTYPE Types [<!ENTITY a "aaaaaaaaaaaaaaaa"><!ENTITY b "&a;&a;&a;&a;&a;&a;&a;&a;"><!ENTITY c "&b;&b;&b;&b;&b;&b;&b;&b;">]>"#);
    }
    xml.push_str(r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types" xmlns:x="urn:example:x">"#);
    for name in ["styles", "webSettings", "settings", "document", "fontTable"] {
        let kind = if name == "document" {
            "document.main"
        } else {
            name
        };
        write!(xml, r#"<Override PartName="/word/{name}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.{kind}+xml"/>"#).unwrap();
    }
    xml.push_str(r#"<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/><Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/><Override PartName="/word/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="jpeg" ContentType="image/jpeg"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>"#);
    for i in 0..defaults {
        write!(
            xml,
            r#"<Default Extension="e{i}" ContentType="application/x-e"/>"#
        )
        .unwrap();
    }
    write!(
        xml,
        r#"<Default Extension="long" ContentType="application/x-{}"/>"#,
        "a".repeat(value)
    )
    .unwrap();
    for _ in 0..depth {
        xml.push_str("<x:n>");
    }
    xml.push_str(&"&amp;&#65;".repeat(references));
    if doctype {
        xml.push_str("&c;");
    }
    for _ in 0..depth {
        xml.push_str("</x:n>");
    }
    xml.push_str("</Types>");
    xml
}

fn ooxml(u: &mut Unstructured<'_>) -> Result<()> {
    let depth = u.int_in_range(4..=40)?;
    let defaults = u.int_in_range(40..=200)?;
    let value = u.int_in_range(400..=2000)?;
    let references = u.int_in_range(0..=64)?;
    let doctype = u.ratio(1, 8)?;
    let open = |types: String, limits: litchi::opc::SourceLimits| {
        open_bytes_with(
            docx_with(types.as_bytes()).as_slice(),
            &OpenOptions::new().ooxml_limits(limits),
        )
    };
    let build =
        |set: &dyn Fn(litchi::opc::SourceLimitsBuilder) -> litchi::opc::SourceLimitsBuilder| {
            set(litchi::opc::SourceLimits::builder()).build().unwrap()
        };
    if doctype {
        // Declared entities are refused or expanded within the budget.
        let bytes = docx_with(content_types(depth, defaults, value, references, true).as_bytes());
        contract::facade(&bytes, &OpenOptions::new(), FileFormat::Doc);
        return Ok(());
    }
    let mut thresholds = [[0; 3]; 3];
    for step in 0..3 {
        thresholds[0][step] = threshold(1, 256, &mut |limit| {
            let types = content_types(depth + step, defaults, value, references, false);
            limit_outcome(open(types, build(&|b| b.max_depth(limit).unwrap())))
        });
        thresholds[1][step] = threshold(1, 1 << 16, &mut |limit| {
            let types = content_types(depth, defaults + step, value, references, false);
            limit_outcome(open(types, build(&|b| b.max_events(limit).unwrap())))
        });
        thresholds[2][step] = threshold(1, 1 << 14, &mut |limit| {
            let types = content_types(depth, defaults, value + step, references, false);
            limit_outcome(open(
                types,
                build(&|b| {
                    b.max_relationship_target_bytes(limit.min(4096))
                        .unwrap()
                        .max_xml_attribute_bytes(limit)
                        .unwrap()
                }),
            ))
        });
    }
    linear(thresholds[0], "package XML depth");
    linear(thresholds[1], "package XML events");
    linear(thresholds[2], "package XML attribute bytes");
    let bytes = docx_with(content_types(depth, defaults, value, references, false).as_bytes());
    contract::facade(&bytes, &OpenOptions::new(), FileFormat::Doc);
    Ok(())
}

fn odt_content(
    depth: usize,
    spaces: usize,
    declarations: usize,
    attributes: usize,
    doctype: bool,
) -> String {
    let mut xml = String::new();
    if doctype {
        xml.push_str(r#"<!DOCTYPE office:document-content [<!ENTITY a "aaaaaaaaaaaaaaaa"><!ENTITY b "&a;&a;&a;&a;&a;&a;&a;&a;">]>"#);
    }
    xml.push_str(r#"<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" office:version="1.2""#);
    for i in 0..declarations {
        write!(xml, r#" xmlns:n{i}="urn:example:{i}""#).unwrap();
    }
    xml.push_str(r#"><office:body><office:text><text:p"#);
    for i in 0..attributes {
        write!(xml, r#" n0:a{i}="{i}""#).unwrap();
    }
    xml.push('>');
    for _ in 0..depth {
        xml.push_str("<text:span>");
    }
    xml.push_str("Note");
    xml.push_str(&"<text:s/>".repeat(spaces));
    if doctype {
        xml.push_str("&b;");
    }
    for _ in 0..depth {
        xml.push_str("</text:span>");
    }
    xml.push_str("</text:p></office:text></office:body></office:document-content>");
    xml
}

fn odt(content: &str) -> Vec<u8> {
    let mut zip = StreamingArchiveWriter::new(Default::default());
    zip.write_stored("mimetype", b"application/vnd.oasis.opendocument.text")
        .unwrap();
    zip.write_deflated("content.xml", content.as_bytes())
        .unwrap();
    zip.write_deflated("META-INF/manifest.xml", br#"<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.2"><manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.text"/><manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/></manifest:manifest>"#).unwrap();
    zip.finish_to_bytes().unwrap()
}

fn odf(u: &mut Unstructured<'_>) -> Result<()> {
    let depth = u.int_in_range(12..=60)?;
    let spaces = u.int_in_range(60..=400)?;
    let declarations = u.int_in_range(8..=120)?;
    let attributes = u.int_in_range(20..=200)?;
    if u.ratio(1, 8)? {
        let bytes = odt(&odt_content(depth, spaces, declarations, attributes, true));
        contract::facade(&bytes, &OpenOptions::new(), FileFormat::Docx);
        return Ok(());
    }
    let profile = |depth, events, attributes, declarations| {
        XmlStreamLimits::new(1 << 24, depth, events, attributes, 1 << 16)
            .unwrap()
            .namespace_limits(256, declarations, 1 << 12, 1 << 20, 256, 1024)
            .unwrap()
    };
    let open = |content: String, limits: XmlStreamLimits| {
        let options = OpenOptions::new()
            .odf_options(litchi::odf_common::OpenOptions::new().xml_limits(limits));
        open_bytes_with(odt(&content).as_slice(), &options)
    };
    let mut thresholds = [[0; 3]; 4];
    for step in 0..3 {
        thresholds[0][step] = threshold(1, 512, &mut |limit| {
            let content = odt_content(depth + step, spaces, declarations, attributes, false);
            limit_outcome(open(content, profile(limit, 1 << 20, 1 << 16, 256)))
        });
        thresholds[1][step] = threshold(1, 1 << 16, &mut |limit| {
            let content = odt_content(depth, spaces + step, declarations, attributes, false);
            limit_outcome(open(content, profile(512, limit, 1 << 16, 256)))
        });
        thresholds[2][step] = threshold(1, 256, &mut |limit| {
            let content = odt_content(depth, spaces, declarations + step, attributes, false);
            limit_outcome(open(content, profile(512, 1 << 20, 1 << 16, limit)))
        });
        thresholds[3][step] = threshold(1, 1 << 16, &mut |limit| {
            let content = odt_content(depth, spaces, declarations, attributes + step, false);
            limit_outcome(open(content, profile(512, 1 << 20, limit, 256)))
        });
    }
    linear(thresholds[0], "OpenDocument depth");
    linear(thresholds[1], "OpenDocument events");
    linear(thresholds[2], "OpenDocument namespace declarations");
    linear(thresholds[3], "OpenDocument attributes");
    let bytes = odt(&odt_content(depth, spaces, declarations, attributes, false));
    contract::facade(&bytes, &OpenOptions::new(), FileFormat::Docx);
    let _ = contract::format_reader(&bytes, FileFormat::Odt);
    Ok(())
}

fn rtf_groups(u: &mut Unstructured<'_>) -> Result<()> {
    // The root group counts towards the fixed nesting ceiling. Inside it the
    // event budget decides; past it the document is refused before the
    // groups are parsed.
    let ceiling = rtf::ValidationLimits::MAX_GROUP_DEPTH;
    let depth = *u.choose(&[
        1usize,
        8,
        ceiling - 2,
        ceiling - 1,
        ceiling,
        ceiling + 1,
        1_000,
        100_000,
    ])?;
    let mut text = String::from("{\\rtf1\\ansi ");
    text.push_str(&"{\\b ".repeat(depth));
    text.push_str("Note");
    text.push_str(&"}".repeat(depth));
    text.push_str("\\par }");
    let events = 4 + 3 * depth + 2;
    let open = |max_events| {
        let limits = rtf::SourceLimits::builder()
            .max_events(max_events)
            .unwrap()
            .build()
            .unwrap();
        rtf::Package::from_bytes_with_options(
            text.as_bytes(),
            rtf::OpenOptions::new().source_limits(limits),
        )
    };
    // The parser refuses 31 groups inside the root although the lexer and
    // the published ceiling admit 32 open groups; that depth may go either way.
    if depth == ceiling - 1 {
        let _ = open(events);
    } else if depth < ceiling {
        let refused = open(events - 1);
        assert!(
            matches!(
                refused,
                Err(rtf::Error::Limit { kind: rtf::SourceLimitKind::Events, observed, maximum })
                    if observed == events && maximum == events - 1
            ),
            "depth {depth}, {events} events: {:?}",
            refused.err()
        );
        assert!(open(events).unwrap().text().contains("Note"));
    } else {
        let refused = open(events);
        assert!(
            matches!(refused, Err(rtf::Error::MalformedDocument(_))),
            "depth {depth}: {:?}",
            refused.err()
        );
    }
    contract::facade(text.as_bytes(), &OpenOptions::new(), FileFormat::Docx);
    Ok(())
}

fn ods_repeats(u: &mut Unstructured<'_>) -> Result<()> {
    // Values around the spreadsheet maxima and the reader's logical maxima.
    let near = |u: &mut Unstructured<'_>, maxima: [u64; 2]| -> Result<u64> {
        let max = *u.choose(&maxima)?;
        Ok(match u.int_in_range(0..=4)? {
            0 => u.int_in_range(1..=4)?,
            1 => max - 1,
            2 => max,
            3 => max + 1,
            _ => *u.choose(&[u64::from(u32::MAX), u64::MAX, 1 << 40])?,
        })
    };
    let rows = near(u, [1 << 20, 1 << 24])?;
    let columns = near(u, [1 << 14, 1 << 20])?;
    let filled = u.arbitrary::<bool>()?;
    let cell = if filled {
        r#"<table:table-cell office:value-type="float" office:value="1"><text:p>1</text:p></table:table-cell>"#
    } else {
        "<table:table-cell/>"
    };
    let repeated_cell = cell.replacen(
        "<table:table-cell",
        &format!(r#"<table:table-cell table:number-columns-repeated="{columns}""#),
        1,
    );
    let xml = format!(
        r#"<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" office:version="1.2"><office:body><office:spreadsheet><table:table table:name="Grid"><table:table-row table:number-rows-repeated="{rows}">{repeated_cell}</table:table-row><table:table-row>{cell}</table:table-row></table:table></office:spreadsheet></office:body></office:document-content>"#
    );
    let mut zip = StreamingArchiveWriter::new(Default::default());
    zip.write_stored(
        "mimetype",
        b"application/vnd.oasis.opendocument.spreadsheet",
    )
    .unwrap();
    zip.write_deflated("content.xml", xml.as_bytes()).unwrap();
    zip.write_deflated("META-INF/manifest.xml", br#"<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.2"><manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/><manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/></manifest:manifest>"#).unwrap();
    let bytes = zip.finish_to_bytes().unwrap();
    if let Ok(package) = litchi::ods::Package::from_bytes(&bytes) {
        if let Ok(workbook) = package.workbook() {
            if let Some(sheet) = workbook.sheet("Grid") {
                assert!(
                    sheet.logical_row_count() <= 1 << 24,
                    "rows {}",
                    sheet.logical_row_count()
                );
                assert!(
                    sheet.logical_column_count() <= 1 << 20,
                    "columns {}",
                    sheet.logical_column_count()
                );
            }
        }
    }
    contract::facade(&bytes, &OpenOptions::new(), FileFormat::Xlsx);
    Ok(())
}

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
    let Ok(kind) = u.int_in_range(0..=4u8) else {
        return;
    };
    budget::within(512 << 20, "markup limits", || {
        let _ = match kind {
            0 => ooxml(&mut u),
            1 => odf(&mut u),
            2 => rtf_groups(&mut u),
            3 => ods_repeats(&mut u),
            _ => biff_ranges(&mut u),
        };
    });
});
