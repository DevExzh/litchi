//! A relationships member created by a source-backed topology plan has a
//! content type even when the manifest has no `rels` Default.

use std::sync::Arc;

use litchi_opc::constants::content_type as ct;
use litchi_opc::{
    OpcPackage, PackURI, SourceBackedPackage, SourceCacheLimits, SourceLimits, SourceReadPolicy,
    SourceTopologyPlan,
};
use soapberry_zip::office::{ArchiveLimits, ArchiveReader, StreamingArchiveWriter};

const TYPES_NS: &str = "http://schemas.openxmlformats.org/package/2006/content-types";
const PACKAGE_REL_NS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const OFFICE_DOCUMENT: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument";
const HYPERLINK: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";
const DOCUMENT: &str = "/word/document.xml";
const DOCUMENT_RELS: &str = "word/_rels/document.xml.rels";

fn package(rels_default: bool, document_rels: bool) -> Vec<u8> {
    let rels_mapping = if rels_default {
        format!(
            r#"<Default Extension="rels" ContentType="{}"/>"#,
            ct::OPC_RELATIONSHIPS
        )
    } else {
        let mut overrides = format!(
            r#"<Override PartName="/_rels/.rels" ContentType="{}"/>"#,
            ct::OPC_RELATIONSHIPS
        );
        if document_rels {
            overrides.push_str(&format!(
                r#"<Override PartName="/word/_rels/document.xml.rels" ContentType="{}"/>"#,
                ct::OPC_RELATIONSHIPS
            ));
        }
        overrides
    };
    let content_types = format!(
        r#"<Types xmlns="{TYPES_NS}">{rels_mapping}<Override PartName="{DOCUMENT}" ContentType="{}"/></Types>"#,
        ct::WML_DOCUMENT
    );
    let mut writer = StreamingArchiveWriter::new(Default::default());
    writer
        .write_stored("[Content_Types].xml", content_types.as_bytes())
        .unwrap();
    writer
        .write_stored(
            "_rels/.rels",
            format!(
                r#"<Relationships xmlns="{PACKAGE_REL_NS}"><Relationship Id="rId1" Type="{OFFICE_DOCUMENT}" Target="word/document.xml"/></Relationships>"#
            )
            .as_bytes(),
        )
        .unwrap();
    writer
        .write_stored("word/document.xml", b"<document/>")
        .unwrap();
    if document_rels {
        writer
            .write_stored(
                DOCUMENT_RELS,
                format!(
                    r#"<Relationships xmlns="{PACKAGE_REL_NS}"><Relationship Id="rIdOld" Type="{HYPERLINK}" Target="https://old.invalid/" TargetMode="External"/></Relationships>"#
                )
                .as_bytes(),
            )
            .unwrap();
    }
    writer.finish_to_bytes().unwrap()
}

fn open(bytes: &[u8]) -> SourceBackedPackage {
    SourceBackedPackage::from_read_at(
        Arc::new(litchi_core::OwnedSource::new(bytes.to_vec())),
        SourceLimits::default(),
        SourceCacheLimits::default(),
        SourceReadPolicy::exact(),
        None,
    )
    .unwrap()
}

fn add_link_plan(id: &str, target: &str) -> SourceTopologyPlan {
    let mut plan = SourceTopologyPlan::new();
    plan.try_add_external_relationship(PackURI::new(DOCUMENT).unwrap(), id, HYPERLINK, target)
        .unwrap();
    plan
}

fn publish(bytes: &[u8], plan: fn() -> SourceTopologyPlan) -> Vec<u8> {
    let document = PackURI::new(DOCUMENT).unwrap();
    let (_, content_types_len) = open(bytes)
        .topology_metadata_lengths(&document, plan())
        .unwrap();
    let mut output = Vec::new();
    open(bytes)
        .write_topology_to_stream(&mut output, plan())
        .unwrap();
    assert_eq!(
        content_types_len,
        member(&output, "[Content_Types].xml").map_or(0, |types| types.len()),
        "the metadata preflight measures the published manifest"
    );
    output
}

fn member(bytes: &[u8], name: &str) -> Option<Vec<u8>> {
    ArchiveReader::new(bytes, ArchiveLimits::default())
        .unwrap()
        .read(name)
        .ok()
}

fn new_link() -> SourceTopologyPlan {
    add_link_plan("rIdNew", "https://new.invalid/?a=1&b=2")
}

fn document_relationships_content_type(bytes: &[u8]) -> String {
    let package = OpcPackage::from_bytes(bytes, SourceLimits::default()).unwrap();
    let relationships = package
        .get_part(&PackURI::new(DOCUMENT).unwrap())
        .unwrap()
        .rels();
    assert_eq!(
        relationships.get("rIdNew").unwrap().target_ref(),
        "https://new.invalid/?a=1&b=2"
    );
    let types = String::from_utf8(member(bytes, "[Content_Types].xml").unwrap()).unwrap();
    types
}

#[test]
fn created_relationships_member_gains_an_override_without_a_rels_default() {
    let source = package(false, false);
    let output = publish(&source, new_link);
    assert!(member(&output, DOCUMENT_RELS).is_some());
    let types = document_relationships_content_type(&output);
    assert!(types.contains(&format!(
        r#"<Override PartName="/word/_rels/document.xml.rels" ContentType="{}"/>"#,
        ct::OPC_RELATIONSHIPS
    )));
    // Removing the relationship again keeps the manifest consistent.
    let removed = {
        let mut plan = SourceTopologyPlan::new();
        plan.try_remove_external_relationship(PackURI::new(DOCUMENT).unwrap(), "rIdNew")
            .unwrap();
        let mut bytes = Vec::new();
        open(&output)
            .write_topology_to_stream(&mut bytes, plan)
            .unwrap();
        bytes
    };
    let removed_types =
        String::from_utf8(member(&removed, "[Content_Types].xml").unwrap()).unwrap();
    // The emptied member stays, so its Override still names a real part.
    assert!(member(&removed, DOCUMENT_RELS).is_some());
    assert!(removed_types.contains("/word/_rels/document.xml.rels"));
}

#[test]
fn created_relationships_member_keeps_a_manifest_with_a_rels_default() {
    let source = package(true, false);
    let output = publish(&source, new_link);
    assert!(member(&output, DOCUMENT_RELS).is_some());
    document_relationships_content_type(&output);
    assert_eq!(
        member(&output, "[Content_Types].xml"),
        member(&source, "[Content_Types].xml")
    );
}

#[test]
fn existing_relationships_member_keeps_its_override_only_manifest() {
    let source = package(false, true);
    let output = publish(&source, new_link);
    document_relationships_content_type(&output);
    assert_eq!(
        member(&output, "[Content_Types].xml"),
        member(&source, "[Content_Types].xml")
    );
}
