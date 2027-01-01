//! Slide design removal follows the presentation catalog and the OPC graph.
use super::{BatchMode, Code, ItemResult, OpenOptions, SourceMode, batch_remove, fixture};
use litchi_opc::{OpcPackage, PackURI};

const SAMPLE: &[u8] = include_bytes!("../../../../test-data/ooxml/pptx/sample.pptx");
const MANY: &[u8] = include_bytes!("../../../../test-data/ooxml/pptx/shape-soft-edges.pptx");

#[test]
fn removal_keeps_surviving_parts_and_undo_restores_the_exact_source() {
    for (input, path, owner, removed) in [
        (
            SAMPLE,
            "/slideMaster[1]/slideLayout[4]",
            "/ppt/slideMasters/slideMaster1.xml",
            &["/ppt/slideLayouts/slideLayout4.xml"][..],
        ),
        (
            MANY,
            "/slideMaster[2]",
            "/ppt/presentation.xml",
            &[
                "/ppt/slideMasters/slideMaster2.xml",
                "/ppt/slideLayouts/slideLayout2.xml",
                "/ppt/theme/theme2.xml",
            ][..],
        ),
        (
            MANY,
            "/slideLayout[2]",
            "/ppt/slideMasters/slideMaster2.xml",
            &["/ppt/slideLayouts/slideLayout2.xml"][..],
        ),
    ] {
        let original = OpcPackage::from_bytes(input, Default::default()).unwrap();
        for source in [SourceMode::Auto, SourceMode::Eager] {
            let file = litchi_ops::open_bytes_with(
                input.to_vec(),
                &OpenOptions::new().source_mode(source),
            )
            .unwrap();
            let bytes = file.remove(path).unwrap().to_bytes().unwrap();
            let result = OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
            assert_eq!(original.part_count(), result.part_count() + removed.len());
            for part in original.iter_parts() {
                let name = part.partname();
                if removed.contains(&name.as_str()) {
                    assert!(result.get_part(name).is_err());
                } else if name.as_str() != owner {
                    assert_eq!(
                        result.get_part(name).unwrap().blob(),
                        original.get_part(name).unwrap().blob(),
                        "{name}"
                    );
                }
            }
            let limits = original.read_limits();
            let names = removed
                .iter()
                .map(|&name| PackURI::new(name).unwrap())
                .collect::<Vec<_>>();
            let types = original
                .source_content_types(limits)
                .unwrap()
                .without_parts(&names, limits.max_content_types_bytes())
                .unwrap();
            assert_eq!(
                result.source_content_types(limits).unwrap().bytes(),
                types.bytes()
            );
            let owner = PackURI::new(owner).unwrap();
            let rels = original.get_part(&owner).unwrap().rels();
            let edge = rels
                .iter()
                .find(|r| r.target_partname().ok().as_ref() == names.first())
                .unwrap();
            let expected = original
                .source_relationships(&owner, limits)
                .unwrap()
                .without_relationship(edge.r_id(), limits.max_relationship_xml_bytes())
                .unwrap();
            assert_eq!(
                result.source_relationships(&owner, limits).unwrap().bytes(),
                expected.bytes()
            );
            litchi_pptx::master_layout::validate_master_layout_graph(&result).unwrap();
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let change = file.batch([batch_remove(path)], mode).unwrap();
                assert!(change.file().to_bytes().unwrap() == bytes);
                assert!(
                    change
                        .patch()
                        .inverse()
                        .apply(change.file())
                        .unwrap()
                        .to_bytes()
                        .unwrap()
                        == input
                );
            }
        }
    }
}

#[test]
fn used_designs_name_all_slides_and_follow_the_staged_catalog() {
    let deck = fixture();
    for path in ["/slideMaster[1]", "/slideLayout[7]"] {
        let error = deck.remove(path).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedCapability);
        assert!(error.to_string().contains("[1, 2, 3]"), "{error}");
    }
    let commands = || {
        [
            batch_remove("/slideLayout[1]"),
            batch_remove("/slideLayout[6]"),
        ]
    };
    let error = deck.batch(commands(), BatchMode::Atomic).unwrap_err();
    assert_eq!(error.item(), Some(1));
    let change = deck.batch(commands(), BatchMode::BestEffort).unwrap();
    assert!(matches!(&change.value()[1], ItemResult::Failed(e) if e.item()==Some(1)));
    assert!(
        change.file().to_bytes().unwrap()
            == deck.remove("/slideLayout[1]").unwrap().to_bytes().unwrap()
    );
    let empty = litchi_ops::create(litchi_core::FileFormat::Pptx).unwrap();
    assert!(
        empty
            .remove("/slideMaster[1]")
            .unwrap_err()
            .to_string()
            .contains("one slide master")
    );
}

#[test]
fn an_extension_using_the_same_relationship_keeps_the_layout() {
    let mut opc = OpcPackage::from_bytes(SAMPLE, Default::default()).unwrap();
    let master = opc
        .get_part_mut(&PackURI::new("/ppt/slideMasters/slideMaster1.xml").unwrap())
        .unwrap();
    let entry = r#"<p:sldLayoutId id="2147483651" r:id="rId3"/>"#;
    let paired = entry.replace("/>", "><p:extLst/></p:sldLayoutId>");
    let xml = std::str::from_utf8(master.blob()).unwrap().replace(
        "</p:sldMaster>",
        r#"<p:extLst><p:ext uri="custom"><x:extra xmlns:x="urn:extra" r:id="rId4"/></p:ext></p:extLst></p:sldMaster>"#,
    );
    assert!(xml.contains(entry));
    master.set_blob(xml.replace(entry, &paired).into_bytes());
    let mut input = Vec::new();
    opc.write_to(std::io::Cursor::new(&mut input)).unwrap();
    let file = litchi_ops::open_bytes(input.clone()).unwrap();
    let error = file.remove("/slideLayout[4]").unwrap_err();
    assert!(error.to_string().contains("Another reference"), "{error}");
    assert!(file.to_bytes().unwrap() == input);
    let bytes = file.remove("/slideLayout[3]").unwrap().to_bytes().unwrap();
    let result = OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
    let after = result
        .get_part(&PackURI::new("/ppt/slideMasters/slideMaster1.xml").unwrap())
        .unwrap();
    assert_eq!(after.blob(), xml.replace(entry, "").as_bytes());
}

#[test]
fn selecting_a_master_and_its_layout_preserves_other_master_ordinals() {
    let file = litchi_ops::open_bytes(MANY.to_vec()).unwrap();
    let query = super::scoped_slide_query(
        "slideMaster[2], slideMaster[2] > slideLayout[1], slideMaster[3]",
    );
    let change = file.edit(|edit| edit.remove(query)).unwrap();
    let bytes = change.file().to_bytes().unwrap();
    let result = OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
    litchi_pptx::master_layout::validate_master_layout_graph(&result).unwrap();
    for i in 1..=4 {
        let name = PackURI::new(format!("/ppt/slideMasters/slideMaster{i}.xml")).unwrap();
        assert_eq!(result.get_part(&name).is_ok(), matches!(i, 1 | 4));
    }
    assert!(
        change
            .patch()
            .inverse()
            .apply(change.file())
            .unwrap()
            .to_bytes()
            .unwrap()
            == MANY
    );
}
