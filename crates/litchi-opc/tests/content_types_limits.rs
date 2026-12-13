//! The content-types manifest at and just above its XML depth, event and
//! attribute-byte limits.

#![allow(
    clippy::expect_used,
    clippy::unwrap_used,
    reason = "focused limit tests use panic-on-failure assertions"
)]

use litchi_opc::{OpcError, OpcPackage, SourceLimitKind, SourceLimits};
use soapberry_zip::office::{StreamingArchiveLimits, StreamingArchiveWriter};
use std::fmt::Write as _;

const RELS: &str = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#;

/// A manifest with `depth` nested foreign elements, `defaults` extra default
/// mappings and one content type of `value` bytes.
fn manifest(depth: usize, defaults: usize, value: usize) -> String {
    let mut xml = String::from(
        r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types" xmlns:x="urn:example:x"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>"#,
    );
    for i in 0..defaults {
        write!(
            xml,
            r#"<Default Extension="e{i}" ContentType="application/x-e"/>"#
        )
        .unwrap();
    }
    write!(
        xml,
        r#"<Default Extension="long" ContentType="{}"/>"#,
        "a".repeat(value)
    )
    .unwrap();
    xml.push_str(&"<x:n>".repeat(depth));
    xml.push_str(&"</x:n>".repeat(depth));
    xml.push_str("</Types>");
    xml
}

fn package(types: &str) -> Vec<u8> {
    let mut writer = StreamingArchiveWriter::new(StreamingArchiveLimits::default());
    writer
        .write_stored("[Content_Types].xml", types.as_bytes())
        .unwrap();
    writer.write_stored("_rels/.rels", RELS.as_bytes()).unwrap();
    writer.write_stored("word/document.xml", b"<doc/>").unwrap();
    writer.finish_to_bytes().unwrap()
}

fn open(types: &str, limits: SourceLimits) -> Result<OpcPackage, OpcError> {
    OpcPackage::from_vec(package(types), limits)
}

fn limited(
    set: impl FnOnce(litchi_opc::SourceLimitsBuilder) -> litchi_opc::SourceLimitsBuilder,
) -> SourceLimits {
    set(SourceLimits::builder()).build().unwrap()
}

fn refused(types: &str, limits: SourceLimits, expected: SourceLimitKind, observed: u64) {
    match open(types, limits) {
        Err(OpcError::Limit {
            kind,
            observed: actual,
            maximum,
        }) if kind == expected && actual == observed && maximum == observed - 1 => {},
        other => panic!("expected {expected:?} at {observed}, got {:?}", other.err()),
    }
}

#[test]
fn depth_counts_the_root_and_every_skipped_foreign_element() {
    for nested in [1, 5, 31] {
        let types = manifest(nested, 0, 8);
        let depth = nested + 1;
        open(&types, limited(|b| b.max_depth(depth).unwrap())).unwrap();
        refused(
            &types,
            limited(|b| b.max_depth(depth - 1).unwrap()),
            SourceLimitKind::Depth,
            depth as u64,
        );
    }
}

#[test]
fn every_element_boundary_and_the_end_of_input_is_an_event() {
    for (nested, defaults) in [(0, 0), (4, 50), (2, 300)] {
        let types = manifest(nested, defaults, 8);
        // Two fixed defaults, the long default, the root's start and end,
        // each foreign element's start and end, and the end of input.
        let events = 2 + defaults + 1 + 2 + 2 * nested + 1;
        open(&types, limited(|b| b.max_events(events).unwrap())).unwrap();
        refused(
            &types,
            limited(|b| b.max_events(events - 1).unwrap()),
            SourceLimitKind::Events,
            events as u64,
        );
    }
}

#[test]
fn attribute_bytes_are_charged_per_value() {
    for value in [200, 500, 4000] {
        let types = manifest(1, 3, value);
        let at = |limit: usize| {
            limited(|b| {
                b.max_relationship_target_bytes(limit.min(4096))
                    .unwrap()
                    .max_xml_attribute_bytes(limit)
                    .unwrap()
            })
        };
        open(&types, at(value)).unwrap();
        refused(
            &types,
            at(value - 1),
            SourceLimitKind::XmlAttributeBytes,
            value as u64,
        );
    }
}
