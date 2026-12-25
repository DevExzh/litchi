use super::PartPatch;
use litchi_opc::{BlobPart, OpcPackage, PackURI, TargetMode};
use soapberry_zip::office::StreamingArchiveWriter;
use std::sync::Arc;

const CONTENT_TYPES_A: &[u8] = br#"<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
</Types>
"#;

const CONTENT_TYPES_B: &[u8] = br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default ContentType="application/xml" Extension="xml"/><Default ContentType="application/vnd.openxmlformats-package.relationships+xml" Extension="rels"/><Override ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml" PartName="/xl/workbook.xml"/></Types>"#;

const ROOT_RELS_A: &[u8] = br#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>
"#;

const ROOT_RELS_B: &[u8] = br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Target="xl/workbook.xml" TargetMode="Internal" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Id="rId1"/></Relationships>"#;

fn package(content_types: &[u8], root_relationships: &[u8]) -> OpcPackage {
    let mut writer =
        StreamingArchiveWriter::new(soapberry_zip::office::StreamingArchiveLimits::default());
    writer
        .write_stored("[Content_Types].xml", content_types)
        .unwrap();
    writer
        .write_stored("_rels/.rels", root_relationships)
        .unwrap();
    writer
        .write_stored(
            "xl/workbook.xml",
            br#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>"#,
        )
        .unwrap();
    OpcPackage::from_bytes(
        &writer.finish_to_bytes().unwrap(),
        litchi_opc::SourceLimits::default(),
    )
    .unwrap()
}

#[test]
fn lexical_publication_manifests_are_replayed_and_inverted_exactly() {
    let before = package(CONTENT_TYPES_A, ROOT_RELS_A);
    let after = package(CONTENT_TYPES_B, ROOT_RELS_B);
    let patch = PartPatch::capture_all(&before, &after).unwrap();

    assert!(!patch.is_noop());
    assert_eq!(patch.parts(), 1);

    let forward = patch.apply_graph(&before).unwrap();
    assert_eq!(
        forward
            .source_content_types(litchi_opc::SourceLimits::default())
            .unwrap()
            .bytes(),
        after
            .source_content_types(litchi_opc::SourceLimits::default())
            .unwrap()
            .bytes()
    );
    let root = PackURI::new("/").unwrap();
    assert_eq!(
        forward
            .source_relationships(&root, litchi_opc::SourceLimits::default())
            .unwrap()
            .bytes(),
        after
            .source_relationships(&root, litchi_opc::SourceLimits::default())
            .unwrap()
            .bytes()
    );

    let restored = patch.inverse().apply_graph(&forward).unwrap();
    assert_eq!(
        restored
            .source_content_types(litchi_opc::SourceLimits::default())
            .unwrap()
            .bytes(),
        before
            .source_content_types(litchi_opc::SourceLimits::default())
            .unwrap()
            .bytes()
    );
    assert_eq!(
        restored
            .source_relationships(&root, litchi_opc::SourceLimits::default())
            .unwrap()
            .bytes(),
        before
            .source_relationships(&root, litchi_opc::SourceLimits::default())
            .unwrap()
            .bytes()
    );
}

#[test]
fn relationship_patch_keeps_unrelated_content_type_additions() {
    let before = package(CONTENT_TYPES_A, ROOT_RELS_A);
    let mut after = before.clone();
    let workbook = PackURI::new("/xl/workbook.xml").unwrap();
    after
        .get_part_mut(&workbook)
        .unwrap()
        .rels_mut()
        .try_add_relationship(
            "urn:litchi:test".to_owned(),
            "https://example.test/".to_owned(),
            "rIdExternal".to_owned(),
            TargetMode::External,
        )
        .unwrap();
    let patch = PartPatch::capture_all(&before, &after).unwrap();

    let mut composed = before.clone();
    composed.add_part(Box::new(BlobPart::new(
        PackURI::new("/custom/unrelated.bin").unwrap(),
        "application/octet-stream".to_owned(),
        vec![1, 2, 3],
    )));
    let forward = patch.apply_graph(&composed).unwrap();
    assert!(
        forward
            .get_part(&PackURI::new("/custom/unrelated.bin").unwrap())
            .is_ok()
    );
    assert!(
        forward
            .get_part(&workbook)
            .unwrap()
            .rels()
            .get("rIdExternal")
            .is_some()
    );

    let restored = patch.inverse().apply_graph(&forward).unwrap();
    assert!(
        restored
            .get_part(&PackURI::new("/custom/unrelated.bin").unwrap())
            .is_ok()
    );
    assert!(
        restored
            .get_part(&workbook)
            .unwrap()
            .rels()
            .get("rIdExternal")
            .is_none()
    );
}

#[test]
fn structural_content_type_patch_composes_with_unrelated_parts_both_directions() {
    let before = package(CONTENT_TYPES_A, ROOT_RELS_A);
    let mut after = before.clone();
    after.add_part(Box::new(BlobPart::new(
        PackURI::new("/custom/changed.bin").unwrap(),
        "application/x-litchi-changed".to_owned(),
        vec![4, 5, 6],
    )));
    let patch = PartPatch::capture_all(&before, &after).unwrap();

    let mut composed = before.clone();
    composed.add_part(Box::new(BlobPart::new(
        PackURI::new("/custom/unrelated.bin").unwrap(),
        "application/x-litchi-unrelated".to_owned(),
        vec![7, 8, 9],
    )));
    let forward = patch.apply_graph(&composed).unwrap();
    assert!(
        forward
            .get_part(&PackURI::new("/custom/changed.bin").unwrap())
            .is_ok()
    );
    assert!(
        forward
            .get_part(&PackURI::new("/custom/unrelated.bin").unwrap())
            .is_ok()
    );

    let restored = patch.inverse().apply_graph(&forward).unwrap();
    assert!(
        restored
            .get_part(&PackURI::new("/custom/changed.bin").unwrap())
            .is_err()
    );
    assert!(
        restored
            .get_part(&PackURI::new("/custom/unrelated.bin").unwrap())
            .is_ok()
    );
}

#[test]
fn mixed_lexical_and_structural_content_types_are_exact_both_directions() -> crate::Result<()> {
    let before = package(CONTENT_TYPES_A, ROOT_RELS_A);
    let mut after = before.clone();
    let changed = PackURI::new("/custom/changed.bin").unwrap();
    after.add_part(Box::new(BlobPart::new(
        changed.clone(),
        "application/x-litchi-changed".to_owned(),
        vec![4, 5, 6],
    )));
    let current = after
        .source_content_types(after.read_limits())?
        .bytes()
        .to_vec();
    let lexical = current
        .windows(b"</Types>".len())
        .position(|window| window == b"</Types>")
        .map(|at| {
            let mut bytes = current.clone();
            bytes.insert(at, b'\n');
            bytes
        })
        .expect("authored content-types root");
    after.try_replace_content_types_bytes(&current, Arc::new(lexical), after.read_limits())?;
    let patch = PartPatch::capture_all(&before, &after).unwrap();

    let mut unrelated = before.clone();
    unrelated.add_part(Box::new(BlobPart::new(
        PackURI::new("/custom/unrelated.bin").unwrap(),
        "application/x-litchi-unrelated".to_owned(),
        vec![7, 8, 9],
    )));
    assert!(matches!(
        patch.apply_graph(&unrelated),
        Err(crate::Error::PatchConflict { .. })
    ));

    let forward = patch.apply_graph(&before).unwrap();
    assert_eq!(
        forward
            .source_content_types(forward.read_limits())
            .unwrap()
            .bytes(),
        after
            .source_content_types(after.read_limits())
            .unwrap()
            .bytes()
    );
    let restored = patch.inverse().apply_graph(&forward).unwrap();
    assert_eq!(
        restored
            .source_content_types(restored.read_limits())
            .unwrap()
            .bytes(),
        before
            .source_content_types(before.read_limits())
            .unwrap()
            .bytes()
    );
    assert!(restored.get_part(&changed).is_err());
    Ok(())
}
