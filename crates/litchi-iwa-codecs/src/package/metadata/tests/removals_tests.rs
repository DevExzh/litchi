use super::*;

#[test]
fn removal_preserves_unrelated_raw_records_and_last_identifier() {
    let selector = ComponentSelector::new(1, "a.iwa");
    let target = ComponentSelector::new(2, "b.iwa");
    let selected_uuid = UuidBits::new(10, 20);
    let mut a = component(
        1,
        "a.iwa",
        None,
        &[(5, selected_uuid), (6, UuidBits::new(30, 40))],
        &[(6, 2, Some(5), Some(0)), (6, 2, Some(6), Some(1))],
    );
    let unrelated_ownerless = data_reference(70, &[], true);
    let selected_data = data_reference(71, &[(5, 2), (6, 3)], true);
    bytes_field(&mut a, 7, &unrelated_ownerless);
    bytes_field(&mut a, 7, &selected_data);
    put_key(&mut a, 53, 0);
    a.extend_from_slice(&[0x81, 0x00]);
    let noncanonical_unknown = [0xa8, 0x03, 0x81, 0x00];
    put_key(&mut a, 52, 3);
    put_varint_field(&mut a, 1, 0);
    put_key(&mut a, 52, 4);
    let b = component(2, "b.iwa", None, &[], &[]);
    let source = metadata(10, &[a, b.clone()], &[]);
    let uuids = [ObjectUuidRemoval::new(selector, 5, selected_uuid)];
    let externals = [ExternalReferenceRemoval::new(
        selector,
        target,
        5,
        Some(false),
    )];
    let owners = [DataReferenceOwnerRemoval::new(selector, 71, 5, 2)];
    let output = remove_package_metadata(
        &source,
        RemovalBatch::new(10, &uuids, &externals, &owners),
        options(&source),
    )
    .unwrap();
    assert_eq!(output.report().removals(), 3);
    assert_eq!(output.report().additions(), 0);
    assert!(
        output
            .bytes()
            .windows(unrelated_ownerless.len())
            .any(|window| window == unrelated_ownerless)
    );
    assert!(output.bytes().windows(b.len()).any(|window| window == b));
    assert!(
        output
            .bytes()
            .windows(noncanonical_unknown.len())
            .any(|window| window == noncanonical_unknown)
    );
    let inspection = inspect_package_metadata_with_visitor(
        output.bytes(),
        options(output.bytes()),
        &mut Facts::default(),
    )
    .unwrap();
    assert_eq!(inspection.last_object_identifier(), 10);
}

#[test]
fn removal_can_release_watermark_without_registry_records_and_replay_exactly() {
    let source = metadata(
        10,
        &[component(1, "a.iwa", None, &[], &[])],
        &[component(2, "old.iwa", None, &[], &[])],
    );
    let batch = RemovalBatch::new(10, &[], &[], &[]).with_new_last_object_identifier(7);

    reset_work_charges();
    let baseline = remove_package_metadata(&source, batch, options(&source)).unwrap();
    assert_eq!(baseline.report().removals(), 0);
    assert_eq!(baseline.report().additions(), 0);
    assert_eq!(scalar_values(baseline.bytes(), 1), vec![7]);
    assert_eq!(work_charges(), baseline.report().work_bytes());
    assert!(
        baseline
            .bytes()
            .windows(3)
            .any(|window| window == [0x90, 0x03, 0x07])
    );
    assert!(
        baseline
            .bytes()
            .windows(4)
            .any(|window| window == [0x9b, 0x03, 0x08, 0x00])
    );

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
    reset_work_charges();
    let replay = remove_package_metadata(&source, batch, exact).unwrap();
    assert_eq!(replay.bytes(), baseline.bytes());
    assert_eq!(replay.report(), baseline.report());
    assert_eq!(work_charges(), report.work_bytes());
}

#[test]
fn removal_watermark_equal_preserves_root_bytes_and_zero_is_rejected_atomically() {
    let source = metadata(10, &[], &[]);
    let equal = RemovalBatch::new(10, &[], &[], &[]).with_new_last_object_identifier(10);
    let equal_output = remove_package_metadata(&source, equal, options(&source)).unwrap();
    assert_eq!(equal_output.bytes(), source);

    let zero = RemovalBatch::new(10, &[], &[], &[]).with_new_last_object_identifier(0);
    let before_allocations = output_allocations();
    let error = remove_package_metadata(&source, zero, options(&source)).unwrap_err();
    assert_eq!(reason(error), InvalidReason::InvalidIdentifier);
    assert_eq!(output_allocations(), before_allocations);
    assert_eq!(source, metadata(10, &[], &[]));
}

#[test]
fn removal_applies_uuid_drop_and_watermark_release_atomically() {
    let selector = ComponentSelector::new(1, "a.iwa");
    let uuid = UuidBits::new(10, 20);
    let source = metadata(10, &[component(1, "a.iwa", None, &[(10, uuid)], &[])], &[]);
    let removals = [ObjectUuidRemoval::new(selector, 10, uuid)];
    let batch = RemovalBatch::new(10, &removals, &[], &[]).with_new_last_object_identifier(7);

    let output = remove_package_metadata(&source, batch, options(&source)).unwrap();
    assert_eq!(output.report().removals(), 1);
    assert_eq!(scalar_values(output.bytes(), 1), vec![7]);
    assert!(
        !output
            .bytes()
            .windows(uuid_entry(10, uuid).len())
            .any(|window| { window == uuid_entry(10, uuid) })
    );
    assert_eq!(
        inspect_package_metadata_with_visitor(
            output.bytes(),
            options(output.bytes()),
            &mut Facts::default(),
        )
        .unwrap()
        .last_object_identifier(),
        7
    );
}

#[test]
fn removal_rejects_watermark_increase_before_output_allocation() {
    let source = metadata(10, &[component(1, "a.iwa", None, &[], &[])], &[]);
    let batch = RemovalBatch::new(10, &[], &[], &[]).with_new_last_object_identifier(11);
    let before = output_allocations();
    let error = remove_package_metadata(&source, batch, options(&source)).unwrap_err();
    assert_eq!(reason(error), InvalidReason::LastIdentifierNotIncreasing);
    assert_eq!(output_allocations(), before);
    assert_eq!(
        source,
        metadata(10, &[component(1, "a.iwa", None, &[], &[])], &[])
    );
}

#[test]
fn external_only_removal_preserves_other_component_owners_of_the_same_object() {
    let selected = ComponentSelector::new(1, "a.iwa");
    let target = ComponentSelector::new(2, "styles.iwa");
    let a = component(1, "a.iwa", None, &[], &[(6, 2, Some(5), Some(0))]);
    let styles = component(2, "styles.iwa", None, &[(5, UuidBits::new(10, 20))], &[]);
    let other = component(3, "other.iwa", None, &[], &[(6, 2, Some(5), Some(0))]);
    let source = metadata(10, &[a, styles, other.clone()], &[]);
    let externals = [ExternalReferenceRemoval::new(
        selected,
        target,
        5,
        Some(false),
    )];

    let output = remove_package_metadata(
        &source,
        RemovalBatch::new(10, &[], &externals, &[]),
        options(&source),
    )
    .unwrap();

    assert_eq!(output.report().removals(), 1);
    assert!(
        output
            .bytes()
            .windows(other.len())
            .any(|window| window == other)
    );
}

#[test]
fn removal_rejects_versioned_ambiguous_and_cross_kind_occurrences() {
    let selector = ComponentSelector::new(1, "a.iwa");
    let uuid = UuidBits::new(10, 20);
    let removals = [ObjectUuidRemoval::new(selector, 5, uuid)];
    let batch = RemovalBatch::new(10, &removals, &[], &[]);
    let current = component(1, "a.iwa", None, &[(5, uuid)], &[]);

    let versioned = component(9, "old.iwa", None, &[(5, uuid)], &[]);
    let source = metadata(10, core::slice::from_ref(&current), &[versioned]);
    assert_eq!(
        reason(remove_package_metadata(&source, batch, options(&source)).unwrap_err()),
        InvalidReason::VersionedRemoval
    );

    let mut ambiguous = current.clone();
    put_varint_field(&mut ambiguous, 20, 5);
    let source = metadata(10, &[ambiguous], &[]);
    assert_eq!(
        reason(remove_package_metadata(&source, batch, options(&source)).unwrap_err()),
        InvalidReason::CrossComponentRemoval
    );

    let hostile_external = component(1, "a.iwa", None, &[(5, uuid)], &[(6, 2, Some(5), None)]);
    let source = metadata(10, &[hostile_external], &[]);
    assert_eq!(
        reason(remove_package_metadata(&source, batch, options(&source)).unwrap_err()),
        InvalidReason::CrossComponentRemoval
    );

    let mut hostile_owner = current;
    bytes_field(&mut hostile_owner, 7, &data_reference(7, &[(5, 1)], false));
    let source = metadata(10, &[hostile_owner], &[]);
    assert_eq!(
        reason(remove_package_metadata(&source, batch, options(&source)).unwrap_err()),
        InvalidReason::CrossComponentRemoval
    );
}

#[test]
fn removal_drops_an_empty_selected_data_reference() {
    let selector = ComponentSelector::new(1, "a.iwa");
    let uuid = UuidBits::new(10, 20);
    let selected = data_reference(71, &[(5, 2)], false);
    let mut current = component(1, "a.iwa", None, &[(5, uuid)], &[]);
    bytes_field(&mut current, 7, &selected);
    let source = metadata(10, &[current], &[]);
    let uuids = [ObjectUuidRemoval::new(selector, 5, uuid)];
    let owners = [DataReferenceOwnerRemoval::new(selector, 71, 5, 2)];
    let output = remove_package_metadata(
        &source,
        RemovalBatch::new(10, &uuids, &[], &owners),
        options(&source),
    )
    .unwrap();
    assert!(
        !output
            .bytes()
            .windows(selected.len())
            .any(|window| window == selected)
    );
}

#[test]
fn plain_removal_exact_work_includes_rewrite_and_candidate_scans() {
    let selector = ComponentSelector::new(1, "a.iwa");
    let uuid = UuidBits::new(10, 20);
    let selected = data_reference(71, &[(5, 2), (6, 3)], false);
    let mut current = component(1, "a.iwa", None, &[(5, uuid)], &[]);
    bytes_field(&mut current, 7, &selected);
    let source = metadata(10, &[current], &[]);
    let uuids = [ObjectUuidRemoval::new(selector, 5, uuid)];
    let owners = [DataReferenceOwnerRemoval::new(selector, 71, 5, 2)];
    let batch = RemovalBatch::new(10, &uuids, &[], &owners);

    reset_work_charges();
    let baseline = remove_package_metadata(&source, batch, options(&source)).unwrap();
    assert_eq!(work_charges(), baseline.report().work_bytes());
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

    let before = output_allocations();
    let limited = RewriteOptions::new(
        source.len(),
        report.output_bytes(),
        report.fields(),
        report.work_bytes() - 1,
        report.max_depth(),
        report.components_scanned(),
        report.references_scanned(),
        report.removals(),
    );
    assert!(
        remove_package_metadata(&source, batch, limited)
            .unwrap_err()
            .resource_limit()
            .is_some()
    );
    assert_eq!(output_allocations(), before);
}

#[test]
fn removal_output_limit_is_inclusive_and_max_minus_one_precedes_allocation() {
    let selector = ComponentSelector::new(1, "a.iwa");
    let uuid = UuidBits::new(10, 20);
    let current = component(1, "a.iwa", None, &[(5, uuid)], &[]);
    let source = metadata(10, &[current], &[]);
    let uuids = [ObjectUuidRemoval::new(selector, 5, uuid)];
    let batch = RemovalBatch::new(10, &uuids, &[], &[]);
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
            .report(),
        report
    );
    let limited = RewriteOptions::new(
        source.len(),
        report.output_bytes() - 1,
        report.fields(),
        report.work_bytes(),
        report.max_depth(),
        report.components_scanned(),
        report.references_scanned(),
        report.removals(),
    );
    let allocations = output_allocations();
    let error = remove_package_metadata(&source, batch, limited).unwrap_err();
    assert!(matches!(
        error.resource_limit(),
        Some(RewriteLimit::OutputBytes { .. })
    ));
    assert_eq!(output_allocations(), allocations);

    let work_limited = RewriteOptions::new(
        source.len(),
        report.output_bytes(),
        report.fields(),
        report.work_bytes() - 1,
        report.max_depth(),
        report.components_scanned(),
        report.references_scanned(),
        report.removals(),
    );
    let error = remove_package_metadata(&source, batch, work_limited).unwrap_err();
    assert!(matches!(
        error.resource_limit(),
        Some(RewriteLimit::Work { .. })
    ));
}
