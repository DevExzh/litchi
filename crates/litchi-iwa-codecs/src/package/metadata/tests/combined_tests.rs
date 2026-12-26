use super::*;

#[test]
fn combined_transition_replaces_external_edge_and_advances_one_token() {
    let a = component(1, "a.iwa", None, &[], &[(6, 2, Some(5), Some(0))]);
    let b = component(2, "b.iwa", None, &[], &[]);
    let source = token_metadata(50, Some(7), &[a, b], &[]);
    let a_selector = ComponentSelector::new(1, "a.iwa");
    let b_selector = ComponentSelector::new(2, "b.iwa");
    let additions = [ExternalReferenceAddition::new(
        a_selector,
        b_selector,
        5,
        Some(true),
    )];
    let removals = [ExternalReferenceRemoval::new(
        a_selector,
        b_selector,
        5,
        Some(false),
    )];
    let transition = CombinedBatch::new(50, 51, &[], &additions, &[], &removals, &[]);
    // The registry record is owned by A, while the package transaction
    // also changes native component B. Combined coverage therefore
    // requires A and permits B as a token-only selector.
    let selectors = [a_selector, b_selector];
    let batch = CombinedSaveTokenBatch::new(transition, SaveTokenBatch::new(&selectors));
    let output = rewrite_package_metadata_combined_additions_and_removals_and_save_tokens(
        &source,
        batch,
        options(&source),
    )
    .unwrap();
    assert_eq!(scalar_values(output.bytes(), 1), vec![51]);
    assert_eq!(scalar_values(output.bytes(), 8), vec![8]);
    assert_eq!(component_scalar_values(output.bytes(), 1, 12), vec![8]);
    assert_eq!(component_scalar_values(output.bytes(), 2, 12), vec![8]);
    let old = external_reference(2, Some(5), Some(0));
    let new = external_reference(2, Some(5), Some(1));
    assert!(
        !output
            .bytes()
            .windows(old.len())
            .any(|window| window == old)
    );
    assert!(
        output
            .bytes()
            .windows(new.len())
            .any(|window| window == new)
    );
}

#[test]
fn combined_transition_rewrites_equal_sized_component_payloads() {
    let mut a = component(1, "a.iwa", None, &[], &[(6, 2, Some(5), Some(0))]);
    put_varint_field(&mut a, 12, 7);
    let mut b = component(2, "b.iwa", None, &[], &[]);
    put_varint_field(&mut b, 12, 7);
    let source = token_metadata(50, Some(7), &[a, b], &[]);
    let a_selector = ComponentSelector::new(1, "a.iwa");
    let b_selector = ComponentSelector::new(2, "b.iwa");
    let additions = [ExternalReferenceAddition::new(
        a_selector,
        b_selector,
        5,
        Some(true),
    )];
    let removals = [ExternalReferenceRemoval::new(
        a_selector,
        b_selector,
        5,
        Some(false),
    )];
    let transition = CombinedBatch::new(50, 51, &[], &additions, &[], &removals, &[]);
    let selectors = [a_selector, b_selector];
    let batch = CombinedSaveTokenBatch::new(transition, SaveTokenBatch::new(&selectors));

    let output = rewrite_package_metadata_combined_additions_and_removals_and_save_tokens(
        &source,
        batch,
        options(&source),
    )
    .unwrap();

    assert_eq!(output.bytes().len(), source.len());
    assert_ne!(output.bytes(), source);
    assert_eq!(scalar_values(output.bytes(), 1), vec![51]);
    assert_eq!(scalar_values(output.bytes(), 8), vec![8]);
    assert_eq!(component_scalar_values(output.bytes(), 1, 12), vec![8]);
    assert_eq!(component_scalar_values(output.bytes(), 2, 12), vec![8]);
    let old = external_reference(2, Some(5), Some(0));
    let new = external_reference(2, Some(5), Some(1));
    assert!(
        !output
            .bytes()
            .windows(old.len())
            .any(|window| window == old)
    );
    assert!(
        output
            .bytes()
            .windows(new.len())
            .any(|window| window == new)
    );
}

#[test]
fn combined_transition_adds_and_removes_uuid_records_with_exact_replay() {
    let old_uuid = UuidBits::new(3, 4);
    let a = component(1, "a.iwa", None, &[(5, old_uuid)], &[]);
    let source = token_metadata(50, Some(7), &[a], &[]);
    let selector = ComponentSelector::new(1, "a.iwa");
    let additions = [ObjectUuidAddition::new(
        selector,
        51,
        UuidBits::new(100, 200),
    )];
    let removals = [ObjectUuidRemoval::new(selector, 5, old_uuid)];
    let transition = CombinedBatch::new(50, 51, &additions, &[], &removals, &[], &[]);
    let batch = CombinedSaveTokenBatch::new(
        transition,
        SaveTokenBatch::new(core::slice::from_ref(&selector)),
    );
    let baseline = rewrite_package_metadata_combined_additions_and_removals_and_save_tokens(
        &source,
        batch,
        options(&source),
    )
    .unwrap();
    let report = baseline.report();
    let exact = RewriteOptions::new(
        source.len(),
        report.output_bytes(),
        report.fields(),
        report.work_bytes(),
        report.max_depth(),
        report.components_scanned(),
        report.references_scanned(),
        2,
    );
    let replay = rewrite_package_metadata_combined_additions_and_removals_and_save_tokens(
        &source, batch, exact,
    )
    .unwrap();
    assert_eq!(replay.bytes(), baseline.bytes());
    assert_eq!(replay.report(), baseline.report());
    let old = uuid_entry(5, old_uuid);
    let new = uuid_entry(51, UuidBits::new(100, 200));
    assert!(
        !baseline
            .bytes()
            .windows(old.len())
            .any(|window| window == old)
    );
    assert!(
        baseline
            .bytes()
            .windows(new.len())
            .any(|window| window == new)
    );
    assert_eq!(component_scalar_values(baseline.bytes(), 1, 12), vec![8]);
}
