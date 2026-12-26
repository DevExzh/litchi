use super::*;

#[test]
fn additions_and_save_tokens_are_one_raw_preserving_transition() {
    let selected = token_component(1, "a.iwa", Some(5), false, true);
    let unselected = token_component(2, "b.iwa", Some(4), false, true);
    let versioned = token_component(1, "old.iwa", Some(5), false, true);
    let source = token_metadata(
        10,
        Some(5),
        &[selected.clone(), unselected.clone()],
        core::slice::from_ref(&versioned),
    );
    let selected_selector = ComponentSelector::new(1, "a.iwa");
    let target_selector = ComponentSelector::new(2, "b.iwa");
    let uuid = UuidBits::new(100, 200);
    let object_addition = [ObjectUuidAddition::new(selected_selector, 11, uuid)];
    let reference_addition = [ExternalReferenceAddition::new(
        selected_selector,
        target_selector,
        12,
        Some(false),
    )];
    let additions = Batch::new(10, 12, &object_addition, &reference_addition);
    let save_tokens = SaveTokenBatch::new(core::slice::from_ref(&selected_selector));
    let output_allocations_before = output_allocations();
    let output = rewrite_package_metadata_additions_and_save_tokens(
        &source,
        AdditionSaveTokenBatch::new(additions, save_tokens),
        options(&source),
    )
    .unwrap();

    assert_eq!(scalar_values(output.bytes(), 1), vec![12]);
    assert_eq!(scalar_values(output.bytes(), 8), vec![6]);
    assert_eq!(component_scalar_values(output.bytes(), 1, 12), vec![6]);
    assert!(
        output
            .bytes()
            .windows(unselected.len())
            .any(|window| window == unselected)
    );
    assert!(
        output
            .bytes()
            .windows(versioned.len())
            .any(|window| window == versioned)
    );
    assert!(
        output
            .bytes()
            .windows(6)
            .any(|window| window == [0x9b, 0x03, 0x08, 0x00, 0x9c, 0x03])
    );

    let mut facts = Facts::default();
    inspect_package_metadata_with_visitor(output.bytes(), options(output.bytes()), &mut facts)
        .unwrap();
    assert!(
        facts
            .uuids
            .iter()
            .any(|(component, object, found, current)| {
                *component == 1 && *object == 11 && *found == uuid && *current
            })
    );
    assert!(facts.references.iter().any(
        |(component, target, object, weak, versioned, unknown)| {
            *component == 1
                && *target == 2
                && *object == Some(12)
                && *weak == Some(false)
                && !*versioned
                && !*unknown
        }
    ));
    assert_eq!(
        output_allocations() - output_allocations_before,
        1,
        "one candidate output allocation"
    );
    let report = output.report();
    let exact = RewriteOptions::new(
        source.len(),
        report.output_bytes(),
        report.fields(),
        report.work_bytes(),
        report.max_depth(),
        report.components_scanned(),
        report.references_scanned(),
        report.additions(),
    );
    rewrite_package_metadata_additions_and_save_tokens(
        &source,
        AdditionSaveTokenBatch::new(additions, save_tokens),
        exact,
    )
    .unwrap();

    let limited = RewriteOptions::new(
        source.len(),
        report.output_bytes() - 1,
        report.fields(),
        report.work_bytes(),
        report.max_depth(),
        report.components_scanned(),
        report.references_scanned(),
        report.additions(),
    );
    let allocations_before = output_allocations();
    let error = rewrite_package_metadata_additions_and_save_tokens(
        &source,
        AdditionSaveTokenBatch::new(additions, save_tokens),
        limited,
    )
    .unwrap_err();
    assert!(matches!(
        error.resource_limit(),
        Some(RewriteLimit::OutputBytes { .. })
    ));
    assert_eq!(output_allocations(), allocations_before);
}

#[test]
fn additions_and_save_tokens_append_absent_root_and_component_fields() {
    let selected = token_component(1, "a.iwa", None, false, false);
    let token_only = token_component(2, "b.iwa", None, false, false);
    let source = token_metadata(10, None, &[selected, token_only], &[]);
    let selector = ComponentSelector::new(1, "a.iwa");
    let token_only_selector = ComponentSelector::new(2, "b.iwa");
    let uuid = [ObjectUuidAddition::new(selector, 11, UuidBits::new(7, 8))];
    let additions = Batch::new(10, 11, &uuid, &[]);
    let selectors = [selector, token_only_selector];
    let save_tokens = SaveTokenBatch::new(&selectors);
    let output = rewrite_package_metadata_additions_and_save_tokens(
        &source,
        AdditionSaveTokenBatch::new(additions, save_tokens),
        options(&source),
    )
    .unwrap();
    assert_eq!(scalar_values(output.bytes(), 1), vec![11]);
    assert_eq!(scalar_values(output.bytes(), 8), vec![1]);
    assert_eq!(component_scalar_values(output.bytes(), 1, 12), vec![1]);
    assert_eq!(component_scalar_values(output.bytes(), 2, 12), vec![1]);
    let report = output.report();
    let exact = RewriteOptions::new(
        source.len(),
        report.output_bytes(),
        report.fields(),
        report.work_bytes(),
        report.max_depth(),
        report.components_scanned(),
        report.references_scanned(),
        report.additions(),
    );
    rewrite_package_metadata_additions_and_save_tokens(
        &source,
        AdditionSaveTokenBatch::new(additions, save_tokens),
        exact,
    )
    .unwrap();
}

#[test]
fn prepared_additions_and_save_tokens_replay_exact_execution_limits_before_allocation() {
    let selected = token_component(1, "a.iwa", Some(5), false, true);
    let unselected = token_component(2, "b.iwa", Some(4), false, true);
    let versioned = token_component(1, "old.iwa", Some(5), false, true);
    let source = token_metadata(
        10,
        Some(5),
        &[selected, unselected],
        core::slice::from_ref(&versioned),
    );
    let selected_selector = ComponentSelector::new(1, "a.iwa");
    let target_selector = ComponentSelector::new(2, "b.iwa");
    let object_addition = [ObjectUuidAddition::new(
        selected_selector,
        11,
        UuidBits::new(100, 200),
    )];
    let reference_addition = [ExternalReferenceAddition::new(
        selected_selector,
        target_selector,
        12,
        Some(false),
    )];
    let additions = Batch::new(10, 12, &object_addition, &reference_addition);
    let save_tokens = SaveTokenBatch::new(core::slice::from_ref(&selected_selector));
    let batch = AdditionSaveTokenBatch::new(additions, save_tokens);
    let baseline =
        rewrite_package_metadata_additions_and_save_tokens(&source, batch, options(&source))
            .unwrap();
    let allocations_before = output_allocations();
    let prepared =
        prepare_package_metadata_additions_and_save_tokens(&source, batch, options(&source))
            .unwrap();
    assert_eq!(output_allocations(), allocations_before);
    let prepare_report = prepared.prepare_report();
    assert_eq!(prepare_report.output_bytes(), 0);
    assert_eq!(prepare_report.retained_bytes(), 0);
    let requirements = prepared.execution_requirements();
    let execution = prepared.execute(requirements.exact_limits()).unwrap();
    assert_eq!(execution.bytes(), baseline.bytes());
    assert_eq!(
        add_reports(prepare_report, execution.report()).unwrap(),
        baseline.report()
    );

    for axis in 0..8 {
        let prepared =
            prepare_package_metadata_additions_and_save_tokens(&source, batch, options(&source))
                .unwrap();
        let requirements = prepared.execution_requirements();
        let mut limits = requirements.exact_limits();
        match axis {
            0 => limits.max_output_bytes -= 1,
            1 => limits.max_fields -= 1,
            2 => limits.max_work_bytes -= 1,
            3 => limits.max_components -= 1,
            4 => limits.max_references -= 1,
            5 => limits.max_allocations -= 1,
            6 => limits.max_retained_bytes -= 1,
            _ => limits.max_scratch_bytes -= 1,
        }
        let allocations_before = output_allocations();
        let error = prepared.execute(limits).unwrap_err();
        assert!(error.resource_limit().is_some() || error.allocation_request().is_some());
        assert_eq!(output_allocations(), allocations_before);
    }
}
