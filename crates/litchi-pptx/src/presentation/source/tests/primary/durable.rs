use super::*;
use crate::source::Patch;

fn wire(source: &Package, text: &str) -> Vec<u8> {
    let mut edit = source.edit().unwrap();
    edit.set_shape_text(0, 0_usize, text).unwrap();
    edit.commit().unwrap().patch().to_bytes().unwrap()
}
fn fresh(bytes: Vec<u8>) -> Package {
    Package::from_read_at(Arc::new(litchi_core::OwnedSource::new(bytes))).unwrap()
}
fn read_u32(wire: &[u8], offset: usize) -> usize {
    u32::from_le_bytes(wire[offset..offset + 4].try_into().unwrap()) as usize
}
fn read_u64(wire: &[u8], offset: usize) -> usize {
    u64::from_le_bytes(wire[offset..offset + 8].try_into().unwrap()) as usize
}
fn skip_key(wire: &[u8], offset: usize) -> usize {
    let relationship = offset + 4 + read_u32(wire, offset) + 4;
    relationship + 4 + read_u32(wire, relationship)
}
fn entry_start(wire: &[u8]) -> usize {
    let mut offset = 68;
    for _ in 0..read_u32(wire, 40) + read_u32(wire, 44) {
        offset = skip_key(wire, offset);
    }
    offset + read_u64(wire, 52) + read_u64(wire, 60)
}
fn xml_start(wire: &[u8]) -> usize {
    skip_key(wire, entry_start(wire))
}
fn xmls(wire: &[u8]) -> (&[u8], &[u8]) {
    let start = xml_start(wire);
    let after = start + 8 + read_u64(wire, start);
    (
        &wire[start + 8..after],
        &wire[after + 8..after + 8 + read_u64(wire, after)],
    )
}
fn with_xmls(wire: &[u8], before: &[u8], after: &[u8]) -> Vec<u8> {
    let mut result = wire[..xml_start(wire)].to_vec();
    for xml in [before, after] {
        result.extend_from_slice(&(xml.len() as u64).to_le_bytes());
        result.extend_from_slice(xml);
    }
    result
}

#[test]
fn durable_round_trip_reopens_source_and_replays_inverse_without_reading_unselected_slide() {
    let bytes = fixture();
    let counted = Arc::new(CountingSource::new(bytes.clone()));
    let source = Package::from_read_at(counted.clone()).unwrap();
    let encoded = wire(&source, "portable change");
    assert_eq!(counted.second_payload_reads.load(Ordering::SeqCst), 0);
    let patch = Patch::from_bytes(&encoded).unwrap();
    assert_eq!(patch.to_bytes().unwrap(), encoded);
    drop(source);
    let reopened = fresh(bytes.clone());
    let candidate = reopened.apply(&patch).unwrap().into_package();
    assert_eq!(text(&candidate, 0), "portable change");
    assert_eq!(reopened.to_bytes().unwrap(), bytes);
    assert_eq!(
        candidate
            .apply(&patch.inverse())
            .unwrap()
            .into_package()
            .to_bytes()
            .unwrap(),
        bytes
    );
    let inverse = Patch::from_bytes(&patch.inverse().to_bytes().unwrap()).unwrap();
    let reopened_changed = fresh(candidate.to_bytes().unwrap());
    assert_eq!(
        text(&reopened_changed.apply(&inverse).unwrap().into_package(), 0),
        "First slide"
    );
    assert!(reopened_changed.apply(&patch).is_err());
    assert!(!format!("{patch:?}").contains("portable change"));
}

#[test]
fn durable_replay_preserves_unrelated_destination_overlay() {
    let bytes = fixture();
    let patch = Patch::from_bytes(&wire(&fresh(bytes.clone()), "left")).unwrap();
    let destination = fresh(bytes);
    let mut edit = destination.edit().unwrap();
    edit.set_shape_text(1, 0_usize, "right").unwrap();
    let candidate = edit
        .commit()
        .unwrap()
        .into_package()
        .apply(&patch)
        .unwrap()
        .into_package();
    assert_eq!(text(&candidate, 0), "left");
    assert_eq!(text(&candidate, 1), "right");
}

#[test]
fn durable_binding_and_before_state_drift_refuse_without_changing_destination() {
    let bytes = fixture();
    let encoded = wire(&fresh(bytes.clone()), "changed");
    let patch = Patch::from_bytes(&encoded).unwrap();
    for root_drift in [false, true] {
        let mut raw = litchi_opc::OpcPackage::from_bytes(&bytes, SourceLimits::default()).unwrap();
        if root_drift {
            let root = raw
                .get_part_mut(&PackURI::new("/ppt/presentation.xml").unwrap())
                .unwrap();
            let xml = String::from_utf8(root.blob().to_vec())
                .unwrap()
                .replace("</p:presentation>", "<!-- drift --></p:presentation>");
            root.set_blob(xml.into_bytes());
        } else {
            raw.get_part_mut(&PackURI::new("/ppt/slides/slide1.xml").unwrap())
                .unwrap()
                .rels_mut()
                .add_relationship(
                    "urn:inert".into(),
                    "https://example.invalid".into(),
                    "rIdDrift".into(),
                    true,
                );
        }
        let bytes = litchi_opc::PackageWriter::to_bytes(&raw).unwrap();
        let destination = fresh(bytes.clone());
        assert!(matches!(
            destination.apply(&patch),
            Err(Error::PatchConflict)
        ));
        assert_eq!(destination.to_bytes().unwrap(), bytes);
    }
    let (before, after) = xmls(&encoded);
    let before = String::from_utf8(before.to_vec())
        .unwrap()
        .replace("First slide", "not the source");
    let forged = Patch::from_bytes(&with_xmls(&encoded, before.as_bytes(), after)).unwrap();
    assert!(matches!(
        fresh(bytes).apply(&forged),
        Err(Error::PatchConflict)
    ));
}

#[test]
fn forged_nontext_and_opaque_changes_are_rejected_by_native_owner_proof() {
    let source = fresh(fixture());
    let encoded = wire(&source, "changed");
    let (before, after) = xmls(&encoded);
    for replacement in [
        String::from_utf8(after.to_vec())
            .unwrap()
            .replace("private shape", "renamed shape"),
        String::from_utf8(after.to_vec())
            .unwrap()
            .replace("<p:spPr/>", "<p:spPr><a:xfrm/></p:spPr>"),
        String::from_utf8(after.to_vec())
            .unwrap()
            .replace("</p:sld>", "<!-- injected --></p:sld>"),
    ] {
        assert!(Patch::from_bytes(&with_xmls(&encoded, before, replacement.as_bytes())).is_err());
    }
    let before = String::from_utf8(before.to_vec()).unwrap().replace(
        "</p:cSld>",
        "</p:cSld><p:extLst><p:ext uri=\"urn:opaque\"><a:t>opaque secret</a:t></p:ext></p:extLst>",
    );
    let source = fresh(with_first_slide(before.as_bytes()));
    let encoded = wire(&source, "changed");
    let (before, after) = xmls(&encoded);
    let forged = String::from_utf8(after.to_vec())
        .unwrap()
        .replace("opaque secret", "opaque changed");
    assert!(Patch::from_bytes(&with_xmls(&encoded, before, forged.as_bytes())).is_err());
}

#[test]
fn native_empty_text_and_cdata_changes_transport_and_inverse_exactly() {
    let original = wire(&fresh(fixture()), "changed");
    let (before, _) = xmls(&original);
    for replacement in [
        "<a:t/>",
        "<a:t xml:space=\"preserve\" />",
        "<a:t><![CDATA[First]]> slide</a:t>",
    ] {
        let xml = String::from_utf8(before.to_vec())
            .unwrap()
            .replace("<a:t>First slide</a:t>", replacement);
        let bytes = with_first_slide(xml.as_bytes());
        let patch = Patch::from_bytes(&wire(&fresh(bytes.clone()), "transported")).unwrap();
        let source = fresh(bytes.clone());
        let candidate = source.apply(&patch).unwrap().into_package();
        assert_eq!(text(&candidate, 0), "transported");
        assert_eq!(
            candidate
                .apply(&patch.inverse())
                .unwrap()
                .into_package()
                .to_bytes()
                .unwrap(),
            bytes
        );
    }
}

#[test]
fn bounded_wire_framing_refuses_truncation_unknown_versions_duplicates_and_trailing_bytes() {
    let encoded = wire(&fresh(fixture()), "changed");
    for end in 0..encoded.len() {
        assert!(Patch::from_bytes(&encoded[..end]).is_err());
    }
    let mut unknown = encoded.clone();
    unknown[7] = b'9';
    assert!(Patch::from_bytes(&unknown).is_err());
    let mut trailing = encoded.clone();
    trailing.push(0);
    assert!(Patch::from_bytes(&trailing).is_err());
    let mut too_many = encoded.clone();
    too_many[48..52].copy_from_slice(&33_u32.to_le_bytes());
    assert!(matches!(
        Patch::from_bytes(&too_many),
        Err(Error::Limit { .. })
    ));
    let mut length = encoded.clone();
    let start = xml_start(&encoded);
    length[start..start + 8].copy_from_slice(&u64::MAX.to_le_bytes());
    assert!(Patch::from_bytes(&length).is_err());
    let mut duplicates = encoded.clone();
    duplicates[48..52].copy_from_slice(&2_u32.to_le_bytes());
    duplicates.extend_from_slice(&encoded[entry_start(&encoded)..]);
    assert!(Patch::from_bytes(&duplicates).is_err());
}

#[test]
fn durable_noop_preserves_signed_source_and_changed_signed_replay_refuses() {
    let signed =
        fs::read("../../test-data/poi/test-data/xmldsign/hello-world-signed.pptx").unwrap();
    let source = fresh(signed.clone());
    let noop = source
        .edit()
        .unwrap()
        .commit()
        .unwrap()
        .patch()
        .to_bytes()
        .unwrap();
    let noop = Patch::from_bytes(&noop).unwrap();
    assert!(noop.is_noop());
    assert_eq!(
        fresh(signed.clone())
            .apply(&noop)
            .unwrap()
            .into_package()
            .to_bytes()
            .unwrap(),
        signed
    );
    // Rebind an unsigned fixture's real delta to the signed root. Its selected
    // slide closure still matches, so the refusal must be signature policy.
    let mut unsigned = crate::Package::from_bytes(&signed).unwrap();
    unsigned = unsigned.unsign().unwrap();
    let mut encoded = wire(&fresh(unsigned.to_bytes().unwrap()), "changed");
    encoded[8..40].copy_from_slice(&noop.to_bytes().unwrap()[8..40]);
    let decoded = Patch::from_bytes(&encoded).unwrap();
    assert!(matches!(
        source.apply(&decoded),
        Err(Error::Opc(
            litchi_opc::OpcError::SignedSourceRequiresExplicitPolicy
        ))
    ));
    assert_eq!(source.to_bytes().unwrap(), signed);
}

#[test]
fn managed_destination_policy_and_retained_payloads_are_independent_of_encoding_source() {
    let bytes = fixture();
    let patch = Patch::from_bytes(&wire(&fresh(bytes.clone()), "portable payload")).unwrap();
    let (budget, cancellation, context) = source_backed_context(16 * 1024 * 1024);
    let destination = Package::from_read_at_with_options(
        Arc::new(litchi_core::OwnedSource::new(bytes)),
        crate::OpenOptions::default()
            .source_limits(SourceLimits::default())
            .execution_context(context),
    )
    .unwrap();
    let candidate = destination.apply(&patch).unwrap().into_package();
    let scene = candidate
        .presentation()
        .unwrap()
        .slide(0)
        .unwrap()
        .scene()
        .unwrap();
    let handle = scene.shape(0_usize).unwrap().unwrap();
    cancellation.cancel();
    assert!(destination.apply(&patch).is_err());
    assert!(candidate.to_bytes().is_err());
    drop((candidate, destination, patch, scene));
    assert!(budget.used(Resource::Memory) > 0);
    assert_eq!(handle.view().name(), Some("private shape"));
    drop(handle);
    assert_eq!(budget.used(Resource::Memory), 0);
}

#[test]
fn destination_xml_event_limit_refuses_expansion_before_publication() {
    let encoded = wire(&fresh(fixture()), "changed");
    let (before, _) = xmls(&encoded);
    let empty = String::from_utf8(before.to_vec())
        .unwrap()
        .replace("<a:t>First slide</a:t>", "<a:t/>");
    let bytes = with_first_slide(empty.as_bytes());
    let patch = Patch::from_bytes(&wire(&fresh(bytes.clone()), "expanded")).unwrap();
    let limits = SourceLimits::builder()
        .max_events(24)
        .unwrap()
        .build()
        .unwrap();
    let projection = SourceBackedPresentation::from_read_at_with_options(
        Arc::new(litchi_core::OwnedSource::new(bytes.clone())),
        crate::OpenOptions::default().source_limits(limits),
    )
    .unwrap();
    let destination = Package::from_presentation(&projection).unwrap();
    assert!(matches!(
        destination.apply(&patch),
        Err(Error::Opc(litchi_opc::OpcError::Limit {
            kind: SourceLimitKind::Events,
            ..
        }))
    ));
    assert_eq!(destination.to_bytes().unwrap(), bytes);
}

#[test]
fn managed_replay_budget_failure_is_atomic_and_recovers() {
    const MEMORY: u64 = 16 * 1024 * 1024;
    let bytes = fixture();
    let patch = Patch::from_bytes(&wire(&fresh(bytes.clone()), "portable")).unwrap();
    let (budget, _cancel, context) = source_backed_context(MEMORY);
    let destination = Package::from_read_at_with_options(
        Arc::new(litchi_core::OwnedSource::new(bytes.clone())),
        crate::OpenOptions::default()
            .source_limits(SourceLimits::default())
            .execution_context(context),
    )
    .unwrap();
    drop(destination.presentation().unwrap().slide(0).unwrap());
    let used = budget.used(Resource::Memory);
    let pressure = budget.reserve(Resource::Memory, MEMORY - used).unwrap();
    assert!(matches!(
        destination.apply(&patch),
        Err(Error::Opc(litchi_opc::OpcError::Execution(
            ExecutionError::ResourceLimit(_)
        )))
    ));
    drop(pressure);
    assert_eq!(budget.used(Resource::Memory), used);
    assert_eq!(destination.to_bytes().unwrap(), bytes);
    let candidate = destination.apply(&patch).unwrap().into_package();
    assert_eq!(text(&candidate, 0), "portable");
    drop((candidate, destination));
    assert_eq!(budget.used(Resource::Memory), 0);
}

#[test]
fn second_slide_conflict_rejects_complete_durable_batch() {
    let bytes = fixture();
    let source = fresh(bytes.clone());
    let mut edit = source.edit().unwrap();
    edit.set_shape_text(0, 0_usize, "left").unwrap();
    edit.set_shape_text(1, 0_usize, "right").unwrap();
    let mut encoded = edit.commit().unwrap().patch().to_bytes().unwrap();
    let offset = encoded
        .windows(b"Second slide".len())
        .position(|value| value == b"Second slide")
        .unwrap();
    encoded[offset..offset + 12].copy_from_slice(b"Oldbad slide");
    let patch = Patch::from_bytes(&encoded).unwrap();
    let destination = fresh(bytes.clone());
    assert!(matches!(
        destination.apply(&patch),
        Err(Error::PatchConflict)
    ));
    assert_eq!(destination.to_bytes().unwrap(), bytes);
}

#[test]
fn decoding_does_not_replace_explicit_source_limits_with_defaults() {
    let encoded = wire(&fresh(fixture()), "changed");
    let (before, _) = xmls(&encoded);
    let value = "x".repeat(SourceLimits::default().max_xml_attribute_bytes() + 1);
    let xml = String::from_utf8(before.to_vec()).unwrap().replace(
        "</p:sld>",
        &format!("<p:extLst><p:ext uri=\"urn:opaque\"><x:meta xmlns:x=\"urn:opaque\" value=\"{value}\"/></p:ext></p:extLst></p:sld>"),
    );
    let bytes = with_first_slide(xml.as_bytes());
    let limits = SourceLimits::builder()
        .max_xml_attribute_bytes(value.len() + 1024)
        .unwrap()
        .build()
        .unwrap();
    let projection = SourceBackedPresentation::from_read_at_with_options(
        Arc::new(litchi_core::OwnedSource::new(bytes.clone())),
        crate::OpenOptions::default().source_limits(limits),
    )
    .unwrap();
    let source = Package::from_presentation(&projection).unwrap();
    let patch = Patch::from_bytes(&wire(&source, "portable")).unwrap();
    assert_eq!(
        text(&source.apply(&patch).unwrap().into_package(), 0),
        "portable"
    );
    assert!(fresh(bytes).apply(&patch).is_err());
}

#[test]
fn durable_root_proof_rejects_changes_outside_slide_order() {
    let encoded = wire(&fresh(fixture()), "changed");
    let after_start = entry_start(&encoded) - read_u64(&encoded, 60);
    let after_end = entry_start(&encoded);
    let after = String::from_utf8(encoded[after_start..after_end].to_vec()).unwrap();
    let forged = after.replace("</p:presentation>", "<!-- injected --></p:presentation>");
    assert_ne!(forged, after);
    let mut bytes = encoded[..after_start].to_vec();
    bytes[60..68].copy_from_slice(&(forged.len() as u64).to_le_bytes());
    bytes.extend_from_slice(forged.as_bytes());
    bytes.extend_from_slice(&encoded[after_end..]);
    assert!(Patch::from_bytes(&bytes).is_err());
}

#[test]
fn durable_text_and_order_patches_allow_large_unchanged_catalogs() {
    let mut builder = crate::builder::Builder::new().unwrap();
    for _ in 0..40 {
        builder
            .presentation()
            .unwrap()
            .add_slide()
            .unwrap()
            .add_text_box("original", 0, 0, 914_400, 914_400);
    }
    let bytes = builder.build().unwrap().to_bytes().unwrap();
    let source = fresh(bytes.clone());
    let mut edit = source.edit().unwrap();
    edit.set_shape_text(39, 0_usize, "last").unwrap();
    edit.move_slide(Position::new(39), Position::new(0))
        .unwrap();
    let patch = Patch::from_bytes(&edit.commit().unwrap().patch().to_bytes().unwrap()).unwrap();
    let replayed = fresh(bytes).apply(&patch).unwrap().into_package();
    assert_eq!(text(&replayed, 0), "last");
    assert_eq!(replayed.presentation().unwrap().slide_count().unwrap(), 40);
}

#[test]
fn durable_text_only_replay_keeps_positional_owner_contexts_supported() {
    let mut raw = litchi_opc::OpcPackage::from_bytes(&fixture(), SourceLimits::default()).unwrap();
    let root = raw
        .get_part_mut(&PackURI::new("/ppt/presentation.xml").unwrap())
        .unwrap();
    let xml = String::from_utf8(root.blob().to_vec())
        .unwrap()
        .replace("</p:presentation>", "<p:custShowLst/></p:presentation>");
    root.set_blob(xml.into_bytes());
    let bytes = litchi_opc::PackageWriter::to_bytes(&raw).unwrap();
    let source = fresh(bytes.clone());
    let patch = Patch::from_bytes(&wire(&source, "text only")).unwrap();
    let changed = fresh(bytes.clone()).apply(&patch).unwrap().into_package();
    assert_eq!(text(&changed, 0), "text only");
    assert_eq!(
        changed
            .apply(&patch.inverse())
            .unwrap()
            .into_package()
            .to_bytes()
            .unwrap(),
        bytes
    );
}

#[test]
fn durable_decode_rejects_redundant_slide_deltas() {
    let encoded = wire(&fresh(fixture()), "changed");
    let (before, _) = xmls(&encoded);
    assert!(Patch::from_bytes(&with_xmls(&encoded, before, before)).is_err());
}

#[test]
fn durable_catalog_counts_are_bounded_before_reserving() {
    let encoded = wire(&fresh(fixture()), "changed");
    let mut oversized = encoded.clone();
    oversized[40..44].copy_from_slice(&100_001_u32.to_le_bytes());
    assert!(matches!(
        Patch::from_bytes(&oversized),
        Err(Error::Limit { .. })
    ));
    let mut root_consumes_frame = encoded;
    let remaining = root_consumes_frame.len() - 68;
    root_consumes_frame[52..60].copy_from_slice(&(remaining as u64).to_le_bytes());
    assert!(Patch::from_bytes(&root_consumes_frame).is_err());
}

#[test]
fn historical_text_box_and_inverse_accept_only_the_original_spelling() {
    let original = fixture();
    let source = fresh(original.clone());
    let mut edit = source.edit().unwrap();
    edit.add_text_box(0, "New", (0, 0, 100, 100)).unwrap();
    let commit = edit.commit().unwrap();
    let forward = commit.patch().to_bytes().unwrap();
    let inverse = commit.patch().inverse().to_bytes().unwrap();
    let (before, after) = xmls(&forward);
    // Recreate both historical wire payloads including their XML length fields.
    let current = std::str::from_utf8(after).unwrap();
    let historical = current.replace("<a:t>New", r#"<a:t xml:space="preserve">New"#);
    assert_ne!(current, historical);
    let forward = with_xmls(&forward, before, historical.as_bytes());
    let inverse = with_xmls(&inverse, historical.as_bytes(), before);
    let patch = Patch::from_bytes(&forward).unwrap();
    let undo = Patch::from_bytes(&inverse).unwrap();
    assert_eq!(patch.inverse().to_bytes().unwrap(), inverse);
    let changed = source.apply(&patch).unwrap().into_package();
    let reopened = fresh(changed.to_bytes().unwrap());
    assert_eq!(
        changed
            .apply(&undo)
            .unwrap()
            .into_package()
            .to_bytes()
            .unwrap(),
        original
    );
    assert_eq!(
        text(&reopened.apply(&undo).unwrap().into_package(), 0),
        "First slide"
    );

    for attribute in [
        r#"xml:space="default""#,
        r#"xml:space="preserve" other="1""#,
        "xml:space='preserve'",
    ] {
        let forged = historical.replace(r#"xml:space="preserve""#, attribute);
        assert!(Patch::from_bytes(&with_xmls(&forward, before, forged.as_bytes())).is_err());
        assert!(Patch::from_bytes(&with_xmls(&inverse, forged.as_bytes(), before)).is_err());
    }
}

/// Reconstruct a text-box addition or a remove-and-add replacement with
/// the requested historical ID and the original durable framing.
fn text_box_pair(
    tree_id: u32,
    remove: bool,
    tail: &str,
    id: u32,
    legacy: bool,
) -> (Vec<u8>, Vec<u8>, Vec<u8>) {
    let xml = format!(
        r#"<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="{tree_id}" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="First"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/></p:sp><p:sp><p:nvSpPr><p:cNvPr id="4" name="Last"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/></p:sp>{tail}</p:spTree></p:cSld></p:sld>"#
    );
    let bytes = with_first_slide(xml.as_bytes());
    let source = fresh(bytes.clone());
    let mut edit = source.edit().unwrap();
    if remove {
        edit.remove_shape(0, 1usize).unwrap();
    }
    let allocated = edit.add_text_box(0, "New", (0, 0, 100, 100)).unwrap();
    let patch = edit.commit().unwrap();
    let forward = patch.patch().to_bytes().unwrap();
    let inverse = patch.patch().inverse().to_bytes().unwrap();
    let header = if remove { b"LPSX0004".as_slice() } else { &[] };
    let body = forward.strip_prefix(header).unwrap();
    let (before, after) = xmls(body);
    let mut historical = std::str::from_utf8(after).unwrap().replace(
        &format!(r#"id="{allocated}" name="Text Box {allocated}""#),
        &format!(r#"id="{id}" name="Text Box {id}""#),
    );
    if legacy {
        historical = historical.replace("<a:t>New", r#"<a:t xml:space="preserve">New"#);
    }
    if tail == "<p:extLst/>" {
        historical = historical.replace(tail, "");
        let start = historical.rfind("<p:sp ").unwrap();
        historical.insert_str(start, tail);
    }
    let encode = |body, left, right| [header, &with_xmls(body, left, right)].concat();
    let add = encode(body, before, historical.as_bytes());
    let undo = encode(
        inverse.strip_prefix(header).unwrap(),
        historical.as_bytes(),
        before,
    );
    (bytes, add, undo)
}

#[test]
fn replacement_suffix_must_reserve_the_shape_tree_id() {
    for legacy in [true, false] {
        let (_, add, undo) = text_box_pair(3, true, "", 3, legacy);
        assert!(Patch::from_bytes(&add).is_err());
        assert!(Patch::from_bytes(&undo).is_err());
    }
}

#[test]
fn replacement_suffix_must_precede_the_tree_extension_list() {
    let (_, add, undo) = text_box_pair(1, true, "<p:extLst/>", 3, true);
    assert!(Patch::from_bytes(&add).is_err());
    assert!(Patch::from_bytes(&undo).is_err());
}

#[test]
fn misplaced_historical_text_box_requests_regeneration() {
    let (_, add, undo) = text_box_pair(1, false, "<p:extLst/>", 5, true);
    for wire in [add, undo] {
        let error = Patch::from_bytes(&wire).unwrap_err().to_string();
        assert!(
            error.contains("p:extLst") && error.contains("regenerate"),
            "{error}"
        );
    }
}

#[test]
fn historical_allocation_allows_a_higher_noncolliding_tree_id_only_for_legacy_boxes() {
    for (remove, id) in [(false, 5), (true, 3)] {
        let (bytes, add, undo) = text_box_pair(42, remove, "", id, true);
        let source = fresh(bytes.clone());
        let patch = Patch::from_bytes(&add).unwrap();
        let inverse = Patch::from_bytes(&undo).unwrap();
        let changed = source.apply(&patch).unwrap().into_package();
        assert_eq!(
            changed
                .apply(&inverse)
                .unwrap()
                .into_package()
                .to_bytes()
                .unwrap(),
            bytes
        );
        let mut edit = source.edit().unwrap();
        assert_eq!(edit.add_text_box(0, "New", (0, 0, 100, 100)).unwrap(), 43);
        for (tail, forged_id, legacy) in [
            ("", id, false),
            ("", if remove { 2 } else { id + 1 }, true),
            (
                r#"<p:extLst><p:ext uri="urn:test"><p:spTgt spid="5"/></p:ext></p:extLst>"#,
                5,
                true,
            ),
        ] {
            let (_, add, undo) = text_box_pair(42, remove, tail, forged_id, legacy);
            assert!(Patch::from_bytes(&add).is_err());
            assert!(Patch::from_bytes(&undo).is_err());
        }
    }
}

#[test]
fn replacement_suffix_cannot_restore_an_invalid_box_as_a_reversed_deletion() {
    for (root, tail) in [(5, ""), (1, "<p:extLst/>")] {
        let (_, add, undo) = text_box_pair(root, false, tail, 5, true);
        for wire in [add, undo] {
            // A removal envelope also tries the inverse direction. Deleting
            // the bad box cannot prove that restoring it is safe.
            let wrapped = [b"LPSX0004".as_slice(), &wire].concat();
            assert!(Patch::from_bytes(&wrapped).is_err());
        }
    }
}
#[test]
fn historical_replacements_check_surviving_ids_across_gaps() {
    for root in [1, 5, 6, 42] {
        let (bytes, forward, inverse) = text_box_pair(root, true, "", 4, true);
        let header = b"LPSX0004";
        let (before, after) = xmls(&forward[header.len()..]);
        let xml = std::str::from_utf8(after).unwrap();
        let start = xml.rfind("<p:sp ").unwrap();
        let end = xml.rfind("</p:spTree>").unwrap();
        // The original editor could add three boxes and remove the middle
        // one. Only the two remaining IDs have to be free.
        let extra = xml[start..end]
            .replace("Text Box 4", "Text Box 6")
            .replace(r#"id="4""#, r#"id="6""#);
        let after = format!("{}{}{}", &xml[..end], extra, &xml[end..]);
        let add = [
            header.as_slice(),
            &with_xmls(&forward[header.len()..], before, after.as_bytes()),
        ]
        .concat();
        let undo = [
            header.as_slice(),
            &with_xmls(&inverse[header.len()..], after.as_bytes(), before),
        ]
        .concat();
        if root == 6 {
            assert!(Patch::from_bytes(&add).is_err());
            assert!(Patch::from_bytes(&undo).is_err());
            continue;
        }
        let source = fresh(bytes.clone());
        let changed = source
            .apply(&Patch::from_bytes(&add).unwrap())
            .unwrap()
            .into_package();
        let inverse = Patch::from_bytes(&undo).unwrap();
        assert_eq!(
            changed
                .apply(&inverse)
                .unwrap()
                .into_package()
                .to_bytes()
                .unwrap(),
            bytes
        );
        let _ = fresh(changed.to_bytes().unwrap()).apply(&inverse).unwrap();
    }
}

#[test]
fn historical_replacement_can_add_before_removing_the_largest_shape() {
    let (bytes, add, undo) = text_box_pair(42, true, "", 5, true);
    let changed = fresh(bytes.clone())
        .apply(&Patch::from_bytes(&add).unwrap())
        .unwrap()
        .into_package();
    assert_eq!(
        changed
            .apply(&Patch::from_bytes(&undo).unwrap())
            .unwrap()
            .into_package()
            .to_bytes()
            .unwrap(),
        bytes
    );
}

#[test]
fn historical_namespace_aliases_cannot_hide_collisions_or_misplaced_boxes() {
    const URI: &str = "http://schemas.openxmlformats.org/presentationml/2006/main";
    for (root, tail, id, accepted) in [
        (42, "", 3, true),
        (3, "", 3, false),
        (1, "<p:extLst/>", 3, false),
    ] {
        let (_, add, undo) = text_box_pair(root, true, tail, id, true);
        for spelling in ["main", "ma&#105;n", "ma&#x69;n"] {
            let uri = URI.replace("main", spelling);
            for prefix in ["z:", ""] {
                let binding = if prefix.is_empty() {
                    "xmlns"
                } else {
                    "xmlns:z"
                };
                let rewrite = |xml: &[u8]| {
                    std::str::from_utf8(xml)
                        .unwrap()
                        .replacen(
                            "<p:cNvPr",
                            &format!(r#"<{prefix}cNvPr {binding}="{uri}""#),
                            1,
                        )
                        .replace(
                            "<p:extLst/>",
                            &format!(r#"<{prefix}extLst {binding}="{uri}"/>"#),
                        )
                };
                for wire in [&add, &undo] {
                    let body = &wire[8..];
                    let (before, after) = xmls(body);
                    let encoded = [
                        &wire[..8],
                        &with_xmls(body, rewrite(before).as_bytes(), rewrite(after).as_bytes()),
                    ]
                    .concat();
                    assert_eq!(
                        Patch::from_bytes(&encoded).is_ok(),
                        accepted,
                        "root {root}, namespace {uri}"
                    );
                }
            }
        }
    }
}

/// Recreate the historical length-prefixed payloads using the ID allocated
/// from the lexical scene. Decode the two directions independently.
fn check_legacy_addition(xml: &str, historical_id: u32, accepted: bool, fresh_id: u32) {
    let bytes = with_first_slide(xml.as_bytes());
    let source = fresh(bytes.clone());
    let mut edit = source.edit().unwrap();
    assert_eq!(
        edit.add_text_box(0, "New", (0, 0, 100, 100)).unwrap(),
        fresh_id
    );
    let commit = edit.commit().unwrap();
    let forward = commit.patch().to_bytes().unwrap();
    let inverse = commit.patch().inverse().to_bytes().unwrap();
    let (before, after) = xmls(&forward);
    let historical = std::str::from_utf8(after)
        .unwrap()
        .replace(
            &format!(r#"id="{fresh_id}" name="Text Box {fresh_id}""#),
            &format!(r#"id="{historical_id}" name="Text Box {historical_id}""#),
        )
        .replace("<a:t>New", r#"<a:t xml:space="preserve">New"#);
    let add = Patch::from_bytes(&with_xmls(&forward, before, historical.as_bytes()));
    let undo = Patch::from_bytes(&with_xmls(&inverse, historical.as_bytes(), before));
    if !accepted {
        assert!(add.is_err() && undo.is_err());
        return;
    }
    let changed = source.apply(&add.unwrap()).unwrap().into_package();
    let undo = undo.unwrap();
    assert_eq!(
        changed
            .apply(&undo)
            .unwrap()
            .into_package()
            .to_bytes()
            .unwrap(),
        bytes
    );
    let _ = fresh(changed.to_bytes().unwrap()).apply(&undo).unwrap();
}

#[test]
fn legacy_mixed_identity_patches_use_the_lexical_scene_and_decoded_collisions() {
    const PML: &str = "http://schemas.openxmlformats.org/presentationml/2006/main";
    const DML: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
    let element = r#"<p:sp><p:nvSpPr><p:cNvPr id="5" name="Shape 5"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/></p:sp>"#;
    let group = |tag: &str, id: u32, child: &str| {
        format!(
            r#"<p:grpSp><p:nvGrpSpPr><{tag} id="{id}" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>{child}</p:grpSp>"#
        )
    };
    let picture = r#"<p:pic><p:nvPicPr><z:cNvPr id="5" name="Photo"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr/></p:pic>"#;
    let uri = PML.replace("/main", "/ma&#x69;n");
    let escaped = element.replace("<p:cNvPr", "<z:cNvPr");
    let child = element.replace(r#"id="5""#, r#"id="3""#);
    // Each case pairs the old XML with the ID chosen from its lexical
    // scene. Only the two group cases collide with the tree's own ID 4.
    for (target, id) in [
        (escaped.clone(), 3),
        (element.replace("p:nvSpPr", "z:nvSpPr"), 6),
        (element.replace("p:", "z:"), 3),
        (element.replace("p:sp>", "z:sp>"), 3),
        (group("p:cNvPr", 3, &escaped), 4),
        (picture.to_owned(), 3),
        (group("z:cNvPr", 5, &child), 4),
        (element.to_owned(), 6),
        (element.replace(r#"id="5""#, r#"id="&#53;""#), 6),
        (
            element.replace("<p:cNvPr", &format!(r#"<cNvPr xmlns="{uri}""#)),
            3,
        ),
        (element.replace(r#"id="5""#, r#"id=" 05 ""#), 3),
    ] {
        let xml = format!(
            r#"<p:sld xmlns:p="{PML}" xmlns:a="{DML}" xmlns:z="{uri}"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="4" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>{}{}</p:spTree></p:cSld></p:sld>"#,
            element.replace(r#"id="5""#, r#"id="2""#),
            target
        );
        check_legacy_addition(&xml, id, id != 4, 6);
    }
}

fn connector(target: u32) -> String {
    format!(
        r#"<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="1" name="link"/><p:cNvCxnSpPr><d:stCxn xmlns:d="http://schemas.openxmlformats.org/drawingml/2006/ma&#105;n" id="{target}" idx="0"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr><p:spPr/></p:cxnSp>"#
    )
}

#[test]
fn legacy_connector_references_reserve_only_their_actual_decoded_target() {
    let wire = wire(&fresh(fixture()), "changed");
    let (before, _) = xmls(&wire);
    for (id, accepted) in [(3, false), (91, true)] {
        let xml = std::str::from_utf8(before)
            .unwrap()
            .replace("</p:spTree>", &format!("{}</p:spTree>", connector(id)));
        check_legacy_addition(&xml, 3, accepted, id + 1);
    }
}

#[test]
fn legacy_removal_cannot_orphan_a_connector_hidden_by_a_namespace_reference() {
    let encoded = wire(&fresh(fixture()), "changed");
    let (slide, _) = xmls(&encoded);
    let before = std::str::from_utf8(slide)
        .unwrap()
        .replace("</p:spTree>", &format!("{}</p:spTree>", connector(2)));
    let mut after = before.clone();
    let first = after.find("<p:sp>").unwrap();
    let end = after.find("</p:sp>").unwrap() + "</p:sp>".len();
    after.replace_range(first..end, "");
    for (from, to) in [(&before, &after), (&after, &before)] {
        let patch = [
            b"LPSX0004".as_slice(),
            &with_xmls(&encoded, from.as_bytes(), to.as_bytes()),
        ]
        .concat();
        assert!(Patch::from_bytes(&patch).is_err());
    }
}

#[test]
fn undecodable_owner_namespace_refuses_durable_replay() {
    let encoded = wire(&fresh(fixture()), "changed");
    let (before, after) = xmls(&encoded);
    let malformed = |part: &[u8]| {
        std::str::from_utf8(part).unwrap().replace(
            "<p:spTree>",
            r#"<p:spTree xmlns:unused="urn:&unresolved;">"#,
        )
    };
    let xml = malformed(before);
    assert!(matches!(
        Patch::from_bytes(&with_xmls(
            &encoded,
            xml.as_bytes(),
            malformed(after).as_bytes()
        )),
        Err(Error::Xml(_))
    ));
}

#[test]
fn activex_control_tokens_preserve_historical_and_fresh_additions() {
    use soapberry_zip::office::{ArchiveLimits, ArchiveReader, StreamingArchiveLimits};
    let input =
        include_bytes!("../../../../../../../test-data/ooxml/pptx/activex/activex_checkbox.pptx");
    let archive = ArchiveReader::new(input, ArchiveLimits::default()).unwrap();
    let mut writer = StreamingArchiveWriter::new(StreamingArchiveLimits::default());
    for name in archive.file_names() {
        let mut data = archive.read(name).unwrap();
        if name == "ppt/slides/slide1.xml" {
            let mut slide = String::from_utf8(data).unwrap();
            // Keep the fixture's VML control choices and the original relationships.
            while let Some(start) = slide.find("<mc:AlternateContent") {
                let choice = start + slide[start..].find("<p:control ").unwrap();
                let end = choice + slide[choice..].find("/>").unwrap() + 2;
                let close = end
                    + slide[end..].find("</mc:AlternateContent>").unwrap()
                    + "</mc:AlternateContent>".len();
                slide.replace_range(end..close, "");
                slide.replace_range(start..choice, "");
            }
            let replacement = concat!(
                r#"<q:control xmlns:q="http://schemas.openxmlformats.org/"#,
                r#"presentationml/2006/ma&#x69;n" spid="_x0000_s1031""#,
            );
            data = slide
                .replacen(r#"<p:control spid="1031""#, replacement, 1)
                .into_bytes();
        }
        writer.write_stored(name, &data).unwrap();
    }
    let bytes = writer.finish_to_bytes().unwrap();
    let source = fresh(bytes.clone());
    let mut edit = source.edit().unwrap();
    assert_eq!(edit.add_text_box(0, "New", (0, 0, 100, 100)).unwrap(), 1034);
    let (committed, patch) = edit.commit().unwrap().into_parts();
    let forward = patch.to_bytes().unwrap();
    let undo = patch.inverse().to_bytes().unwrap();
    let (before, after) = xmls(&forward);
    assert!(
        std::str::from_utf8(before)
            .unwrap()
            .contains("_x0000_s1031")
    );
    let legacy = std::str::from_utf8(after)
        .unwrap()
        .replace("<a:t>New", r#"<a:t xml:space="preserve">New"#);
    for xml in [after, legacy.as_bytes()] {
        let add = Patch::from_bytes(&with_xmls(&forward, before, xml)).unwrap();
        let inverse = Patch::from_bytes(&with_xmls(&undo, xml, before)).unwrap();
        let changed = source.apply(&add).unwrap().into_package();
        if xml == after {
            assert_eq!(changed.to_bytes().unwrap(), committed.to_bytes().unwrap());
        }
        assert_eq!(
            changed
                .apply(&inverse)
                .unwrap()
                .into_package()
                .to_bytes()
                .unwrap(),
            bytes
        );
    }
}
