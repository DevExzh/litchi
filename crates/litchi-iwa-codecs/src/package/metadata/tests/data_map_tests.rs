use super::*;

#[test]
fn root_data_metadata_map_removal_is_exact_and_preserves_unselected_raw_bytes() {
    let map_reference = root_data_metadata_reference(80, Some(7), Some(1), false);
    let mut source = metadata(10, &[component(1, "a.iwa", None, &[], &[])], &[]);
    let mut map_field = Vec::new();
    bytes_field(&mut map_field, 10, &map_reference);
    source.extend_from_slice(&map_field);
    let batch = RemovalBatch::new(10, &[], &[], &[])
        .with_data_metadata_map(DataMetadataMapRemoval::new(80));

    let before_allocations = output_allocations();
    let output = remove_package_metadata(&source, batch, options(&source)).unwrap();

    assert_eq!(output.report().removals(), 1);
    assert_eq!(output.report().additions(), 0);
    assert_eq!(output.report().output_bytes(), output.bytes().len());
    assert_eq!(output_allocations(), before_allocations + 1);
    assert!(
        !output
            .bytes()
            .windows(map_field.len())
            .any(|window| window == map_field)
    );
    // The helper emits field 1 before the root map.  Its framing and the
    // unknown root/group records from `metadata` are source-authoritative.
    assert!(
        output
            .bytes()
            .windows(2)
            .any(|window| window == [0x08, 0x0a])
    );
    assert!(
        output
            .bytes()
            .windows(3)
            .any(|window| window == [0x90, 0x03, 0x07])
    );
    assert!(
        output
            .bytes()
            .windows(6)
            .any(|window| { window == [0x9b, 0x03, 0x08, 0x00, 0x9c, 0x03] })
    );
    assert_eq!(
        inspect_package_metadata_with_visitor(
            output.bytes(),
            options(output.bytes()),
            &mut Facts::default(),
        )
        .unwrap()
        .last_object_identifier(),
        10
    );

    // A map edge for a different object is untouched byte-for-byte while
    // another component registry record is removed.
    let uuid = UuidBits::new(10, 20);
    let unrelated_map = root_data_metadata_reference(81, None, None, true);
    let mut preserved_source = metadata(10, &[component(1, "a.iwa", None, &[(5, uuid)], &[])], &[]);
    let mut preserved_map_field = Vec::new();
    bytes_field(&mut preserved_map_field, 10, &unrelated_map);
    preserved_source.extend_from_slice(&preserved_map_field);
    let uuids = [ObjectUuidRemoval::new(
        ComponentSelector::new(1, "a.iwa"),
        5,
        uuid,
    )];
    let preserved = remove_package_metadata(
        &preserved_source,
        RemovalBatch::new(10, &uuids, &[], &[]),
        options(&preserved_source),
    )
    .unwrap();
    assert!(
        preserved
            .bytes()
            .windows(preserved_map_field.len())
            .any(|window| window == preserved_map_field)
    );
}

#[test]
fn root_data_metadata_map_removal_rejects_malformed_and_hostile_references() {
    let selector = ComponentSelector::new(1, "a.iwa");
    let uuid = UuidBits::new(10, 20);
    let base = |reference: &[u8]| {
        let mut source = metadata(10, &[component(1, "a.iwa", None, &[], &[])], &[]);
        bytes_field(&mut source, 10, reference);
        source
    };
    let batch = |object| {
        RemovalBatch::new(10, &[], &[], &[])
            .with_data_metadata_map(DataMetadataMapRemoval::new(object))
    };

    let mismatch = base(&root_data_metadata_reference(81, None, None, false));
    assert_eq!(
        reason(remove_package_metadata(&mismatch, batch(80), options(&mismatch)).unwrap_err()),
        InvalidReason::RemovalNotFound
    );

    let missing_identifier = base(&[0x10, 0x01]);
    assert_eq!(
        reason(
            remove_package_metadata(&missing_identifier, batch(80), options(&missing_identifier),)
                .unwrap_err()
        ),
        InvalidReason::InvalidIdentifier
    );

    let wrong_wire = base(&[0x0a, 0x01, 0x01]);
    assert_eq!(
        reason(remove_package_metadata(&wrong_wire, batch(80), options(&wrong_wire)).unwrap_err()),
        InvalidReason::MalformedWire
    );

    let duplicate_identifier = base(&[0x08, 0x50, 0x08, 0x50]);
    assert_eq!(
        reason(
            remove_package_metadata(
                &duplicate_identifier,
                batch(80),
                options(&duplicate_identifier),
            )
            .unwrap_err()
        ),
        InvalidReason::MalformedWire
    );

    let duplicate_deprecated_type = base(&[0x08, 0x50, 0x10, 0x01, 0x10, 0x01]);
    assert_eq!(
        reason(
            remove_package_metadata(
                &duplicate_deprecated_type,
                batch(80),
                options(&duplicate_deprecated_type),
            )
            .unwrap_err()
        ),
        InvalidReason::MalformedWire
    );

    let duplicate_deprecated_external = base(&[0x08, 0x50, 0x18, 0x00, 0x18, 0x00]);
    assert_eq!(
        reason(
            remove_package_metadata(
                &duplicate_deprecated_external,
                batch(80),
                options(&duplicate_deprecated_external),
            )
            .unwrap_err()
        ),
        InvalidReason::MalformedWire
    );

    let unknown = root_data_metadata_reference(80, None, None, true);
    let unknown_source = base(&unknown);
    assert_eq!(
        reason(
            remove_package_metadata(&unknown_source, batch(80), options(&unknown_source))
                .unwrap_err()
        ),
        InvalidReason::RemovalMismatch
    );

    let mut noncanonical_identifier = Vec::new();
    put_key(&mut noncanonical_identifier, 1, 0);
    noncanonical_identifier.extend_from_slice(&[0xd0, 0x80, 0x00]);
    let noncanonical_source = base(&noncanonical_identifier);
    assert_eq!(
        reason(
            remove_package_metadata(
                &noncanonical_source,
                batch(80),
                options(&noncanonical_source),
            )
            .unwrap_err()
        ),
        InvalidReason::MalformedWire
    );

    let mut duplicate_root = base(&root_data_metadata_reference(80, None, None, false));
    let duplicate_reference = root_data_metadata_reference(80, None, None, false);
    bytes_field(&mut duplicate_root, 10, &duplicate_reference);
    assert_eq!(
        reason(
            remove_package_metadata(&duplicate_root, batch(80), options(&duplicate_root))
                .unwrap_err()
        ),
        InvalidReason::MalformedWire
    );

    // A root edge cannot be hidden behind a component data identifier or
    // an object UUID removal.  Both collisions must fail before output
    // allocation, leaving the caller-owned source untouched.
    let mut object_collision =
        metadata(10, &[component(1, "a.iwa", None, &[(80, uuid)], &[])], &[]);
    let map = root_data_metadata_reference(80, None, None, false);
    bytes_field(&mut object_collision, 10, &map);
    let original_object_collision = object_collision.clone();
    let uuids = [ObjectUuidRemoval::new(selector, 80, uuid)];
    let error = remove_package_metadata(
        &object_collision,
        RemovalBatch::new(10, &uuids, &[], &[]),
        options(&object_collision),
    )
    .unwrap_err();
    assert_eq!(reason(error), InvalidReason::CrossComponentRemoval);
    assert_eq!(object_collision, original_object_collision);

    let data = data_reference(80, &[(5, 1)], false);
    let mut owner_component = component(1, "a.iwa", None, &[], &[]);
    bytes_field(&mut owner_component, 7, &data);
    let mut data_collision = metadata(10, &[owner_component], &[]);
    bytes_field(&mut data_collision, 10, &map);
    let original_data_collision = data_collision.clone();
    let owners = [DataReferenceOwnerRemoval::new(selector, 80, 5, 1)];
    assert_eq!(
        reason(
            remove_package_metadata(
                &data_collision,
                RemovalBatch::new(10, &[], &[], &owners),
                options(&data_collision),
            )
            .unwrap_err()
        ),
        InvalidReason::CrossComponentRemoval
    );
    assert_eq!(data_collision, original_data_collision);
}

#[test]
fn root_data_metadata_map_removal_is_replayable_and_limits_before_allocation() {
    let map = root_data_metadata_reference(80, Some(7), Some(1), false);
    let mut source = metadata(10, &[component(1, "a.iwa", None, &[], &[])], &[]);
    let mut map_field = Vec::new();
    bytes_field(&mut map_field, 10, &map);
    source.extend_from_slice(&map_field);
    let batch = RemovalBatch::new(10, &[], &[], &[])
        .with_data_metadata_map(DataMetadataMapRemoval::new(80));
    let baseline = remove_package_metadata(&source, batch, options(&source)).unwrap();
    let report = baseline.report();
    let exact = RewriteOptions::new(
        source.len(),
        report.output_bytes(),
        report.fields(),
        report.work_bytes(),
        report.max_depth(),
        report.components_scanned(),
        report.references_scanned(),
        report.removals(),
    );
    assert_eq!(
        remove_package_metadata(&source, batch, exact)
            .unwrap()
            .bytes(),
        baseline.bytes()
    );
    for (output_bytes, work_bytes) in [
        (report.output_bytes().saturating_sub(1), report.work_bytes()),
        (report.output_bytes(), report.work_bytes().saturating_sub(1)),
    ] {
        let before_allocations = output_allocations();
        let error = remove_package_metadata(
            &source,
            batch,
            RewriteOptions::new(
                source.len(),
                output_bytes,
                report.fields(),
                work_bytes,
                report.max_depth(),
                report.components_scanned(),
                report.references_scanned(),
                report.removals(),
            ),
        )
        .unwrap_err();
        assert!(error.resource_limit().is_some());
        // Output-size failure is rejected before allocation. A work-only
        // ceiling may be reached by strict candidate verification after
        // the sole fallible candidate reservation.
        if output_bytes < report.output_bytes() {
            assert_eq!(output_allocations(), before_allocations);
        }
    }
    assert_eq!(source, source.clone());
}

#[test]
fn removal_can_drop_root_data_metadata_map_edge_atomically() {
    let selector = ComponentSelector::new(1, "a.iwa");
    let map_object = 70;
    let uuid = UuidBits::new(10, 20);
    let current = component(1, "a.iwa", None, &[(map_object, uuid)], &[]);
    let mut source = metadata(10, &[current], &[]);
    let reference = root_data_metadata_reference(map_object, Some(2), Some(0), false);
    bytes_field(&mut source, 10, &reference);

    let uuids = [ObjectUuidRemoval::new(selector, map_object, uuid)];
    let removals = RemovalBatch::new(10, &uuids, &[], &[])
        .with_data_metadata_map(DataMetadataMapRemoval::new(map_object));
    reset_work_charges();
    let baseline = remove_package_metadata(&source, removals, options(&source)).unwrap();
    assert_eq!(baseline.report().removals(), 2);
    assert_eq!(work_charges(), baseline.report().work_bytes());
    assert!(
        !baseline
            .bytes()
            .windows(reference.len())
            .any(|window| { window == reference })
    );
    assert!(
        !baseline
            .bytes()
            .windows(reference.len())
            .any(|window| window == reference)
    );

    // Replay the exact aggregate report and prove that the candidate is
    // still one fallible allocation, with max-minus-one output failing
    // before that allocation is attempted.
    let report = baseline.report();
    let exact = RewriteOptions::new(
        source.len(),
        report.output_bytes(),
        report.fields(),
        report.work_bytes(),
        report.max_depth(),
        report.components_scanned(),
        report.references_scanned(),
        report.removals(),
    );
    let before = output_allocations();
    let replay = remove_package_metadata(&source, removals, exact).unwrap();
    assert_eq!(replay.bytes(), baseline.bytes());
    assert_eq!(replay.report(), report);
    assert_eq!(output_allocations(), before + 1);

    let limited = RewriteOptions::new(
        source.len(),
        report.output_bytes().saturating_sub(1),
        report.fields(),
        report.work_bytes(),
        report.max_depth(),
        report.components_scanned(),
        report.references_scanned(),
        report.removals(),
    );
    let before = output_allocations();
    let error = remove_package_metadata(&source, removals, limited).unwrap_err();
    assert!(error.resource_limit().is_some());
    assert_eq!(output_allocations(), before);
    assert_eq!(source.last(), Some(&0x00));
}

#[test]
fn root_data_metadata_map_rejects_deleted_cross_kind_ids_and_hostile_extensions() {
    let selector = ComponentSelector::new(1, "a.iwa");
    let uuid = UuidBits::new(10, 20);

    let mut source = metadata(10, &[component(1, "a.iwa", None, &[(70, uuid)], &[])], &[]);
    let reference = root_data_metadata_reference(70, None, None, false);
    bytes_field(&mut source, 10, &reference);
    let uuids = [ObjectUuidRemoval::new(selector, 70, uuid)];
    let error = remove_package_metadata(
        &source,
        RemovalBatch::new(10, &uuids, &[], &[]),
        options(&source),
    )
    .unwrap_err();
    assert_eq!(reason(error), InvalidReason::CrossComponentRemoval);

    let owners = [DataReferenceOwnerRemoval::new(selector, 70, 71, 1)];
    let error = remove_package_metadata(
        &source,
        RemovalBatch::new(10, &[], &[], &owners),
        options(&source),
    )
    .unwrap_err();
    assert_eq!(reason(error), InvalidReason::CrossComponentRemoval);

    let mut hostile = metadata(10, &[component(1, "a.iwa", None, &[(70, uuid)], &[])], &[]);
    let hostile_reference = root_data_metadata_reference(70, None, None, true);
    bytes_field(&mut hostile, 10, &hostile_reference);
    let removals = [ObjectUuidRemoval::new(selector, 70, uuid)];
    let batch = RemovalBatch::new(10, &removals, &[], &[])
        .with_data_metadata_map(DataMetadataMapRemoval::new(70));
    let error = remove_package_metadata(&hostile, batch, options(&hostile)).unwrap_err();
    assert_eq!(reason(error), InvalidReason::RemovalMismatch);

    // Without deleting the map object, an unknown root reference is
    // source-authoritative and remains byte-identical through an unrelated
    // registry removal.
    let unrelated_uuid = UuidBits::new(30, 40);
    let mut preserved = metadata(
        10,
        &[component(
            1,
            "a.iwa",
            None,
            &[(70, uuid), (71, unrelated_uuid)],
            &[],
        )],
        &[],
    );
    bytes_field(&mut preserved, 10, &hostile_reference);
    let unrelated = [ObjectUuidRemoval::new(selector, 71, unrelated_uuid)];
    let output = remove_package_metadata(
        &preserved,
        RemovalBatch::new(10, &unrelated, &[], &[]),
        options(&preserved),
    )
    .unwrap();
    assert!(
        output
            .bytes()
            .windows(hostile_reference.len())
            .any(|window| { window == hostile_reference })
    );
}
