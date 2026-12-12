#![no_main]

//! Package XML, OpenDocument XML and RTF groups generated at and just above
//! their configured limits.
//!
//! For three sizes of the same document the target computes the smallest
//! limit each one needs, checks that the document opens at that limit and is
//! refused as a limit one below it, and then sends the document through the
//! facade contract.

#[path = "../../../soapberry-zip/fuzz/fuzz_targets/structure/budget.rs"]
mod budget;
#[path = "structure/contract.rs"]
mod contract;
#[path = "structure/rtf_bound.rs"]
mod rtf_bound;
#[path = "../../../soapberry-zip/fuzz/fuzz_targets/structure/zip.rs"]
mod zip;

use libfuzzer_sys::{
    arbitrary::{Result, Unstructured},
    fuzz_target,
};
use litchi::{Code, FileFormat, OpenOptions, odf_common::XmlStreamLimits, open_bytes_with, rtf};
use soapberry_zip::office::StreamingArchiveWriter;
use std::fmt::Write as _;
use zip::Member;

#[global_allocator]
static ALLOCATOR: budget::Counting = budget::Counting;

const DOCX: &[u8] = include_bytes!("../../../../test-data/ooxml/docx/documentProperties.docx");

/// Checks that a document opens at `expected` and is refused as a limit one
/// below it. A mismatch is recorded in `mismatches` together with the actual
/// threshold, so one input reports every formula that disagrees.
fn at_threshold(
    mismatches: &mut Vec<String>,
    what: &str,
    expected: usize,
    accepts: &mut dyn FnMut(usize) -> Option<bool>,
) {
    let (at, below) = (accepts(expected), accepts(expected - 1));
    if at == Some(true) && below == Some(false) {
        return;
    }
    let (mut low, mut high) = (1, expected.saturating_mul(4).max(64));
    while low < high {
        let middle = low + (high - low) / 2;
        match accepts(middle) {
            Some(true) => high = middle,
            _ => low = middle + 1,
        }
    }
    mismatches.push(format!(
        "{what}: expected {expected} ({at:?} at it, {below:?} below), found {high}"
    ));
}

fn limit_outcome(result: std::result::Result<litchi::File, litchi::Error>) -> Option<bool> {
    match result {
        Ok(file) => file.text().ok().map(|_| true),
        Err(error) if error.code() == Code::LimitExceeded => Some(false),
        Err(_) => None,
    }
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
    let mut mismatches = Vec::new();
    for step in 0..3 {
        // The root and every nested foreign element.
        let expected = depth + step + 1;
        at_threshold(
            &mut mismatches,
            "package XML depth",
            expected,
            &mut |limit| {
                let types = content_types(depth + step, defaults, value, references, false);
                limit_outcome(open(types, build(&|b| b.max_depth(limit).unwrap())))
            },
        );
        // The declaration, eight overrides, three fixed and `defaults` extra
        // defaults, the long default, the root's two boundaries, each nested
        // element's two boundaries, each reference and the end of input.
        let extra = defaults + step;
        let expected = 1 + 8 + 3 + extra + 1 + 2 + 2 * depth + 2 * references + 1;
        at_threshold(
            &mut mismatches,
            "package XML events",
            expected,
            &mut |limit| {
                let types = content_types(depth, extra, value, references, false);
                limit_outcome(open(types, build(&|b| b.max_events(limit).unwrap())))
            },
        );
        // The longest attribute value: the long content type.
        let expected = "application/x-".len() + value + step;
        at_threshold(
            &mut mismatches,
            "package XML attribute bytes",
            expected,
            &mut |limit| {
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
            },
        );
    }
    assert!(
        mismatches.is_empty(),
        "depth {depth}, defaults {defaults}, value {value}, references {references}: {mismatches:#?}"
    );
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
    let mut mismatches = Vec::new();
    for step in 0..3 {
        // The reader counts one level for the document itself, then the
        // content root, body, text and paragraph elements and every span.
        let expected = 5 + depth + step;
        at_threshold(
            &mut mismatches,
            "OpenDocument depth",
            expected,
            &mut |limit| {
                let content = odt_content(depth + step, spaces, declarations, attributes, false);
                limit_outcome(open(content, profile(limit, 1 << 20, 1 << 16, 256)))
            },
        );
        // Both boundaries of the four fixed elements and of every span, the
        // text, each space element and the end of input.
        let expected = 8 + 2 * depth + 1 + spaces + step + 1;
        at_threshold(
            &mut mismatches,
            "OpenDocument events",
            expected,
            &mut |limit| {
                let content = odt_content(depth, spaces + step, declarations, attributes, false);
                limit_outcome(open(content, profile(512, limit, 1 << 16, 256)))
            },
        );
        // The office and text prefixes and the generated declarations.
        let expected = 2 + declarations + step;
        at_threshold(
            &mut mismatches,
            "OpenDocument namespace declarations",
            expected,
            &mut |limit| {
                let content = odt_content(depth, spaces, declarations + step, attributes, false);
                limit_outcome(open(content, profile(512, 1 << 20, 1 << 16, limit)))
            },
        );
        // Every attribute in the part: the root's two fixed namespace
        // declarations, its generated ones and its version, and the
        // paragraph's generated attributes.
        let expected = 3 + declarations + attributes + step;
        at_threshold(
            &mut mismatches,
            "OpenDocument attributes",
            expected,
            &mut |limit| {
                let content = odt_content(depth, spaces, declarations, attributes + step, false);
                limit_outcome(open(content, profile(512, 1 << 20, limit, 256)))
            },
        );
    }
    assert!(
        mismatches.is_empty(),
        "depth {depth}, spaces {spaces}, declarations {declarations}, attributes {attributes}: {mismatches:#?}"
    );
    let bytes = odt(&odt_content(depth, spaces, declarations, attributes, false));
    contract::facade(&bytes, &OpenOptions::new(), FileFormat::Docx);
    let _ = contract::format_reader(&bytes, FileFormat::Odt);
    Ok(())
}

fn rtf_groups(u: &mut Unstructured<'_>) -> Result<()> {
    // Within the reader's nesting bound the event budget decides; past it the
    // document is refused as malformed before the groups are parsed.
    let bound = rtf_bound::MAX_OPEN_GROUPS;
    let depth = *u.choose(&[
        1usize,
        8,
        bound - 2,
        bound - 1,
        bound,
        bound + 1,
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
    if rtf_bound::too_deep(depth) {
        let refused = open(events);
        assert!(
            matches!(refused, Err(rtf::Error::MalformedDocument(_))),
            "depth {depth}: {:?}",
            refused.err()
        );
    } else {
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
    }
    contract::facade(text.as_bytes(), &OpenOptions::new(), FileFormat::Docx);
    Ok(())
}

fuzz_target!(|data: &[u8]| {
    let mut u = Unstructured::new(data);
    let Ok(kind) = u.int_in_range(0..=2u8) else {
        return;
    };
    budget::within(512 << 20, "markup limits", || {
        let _ = match kind {
            0 => ooxml(&mut u),
            1 => odf(&mut u),
            _ => rtf_groups(&mut u),
        };
    });
});
