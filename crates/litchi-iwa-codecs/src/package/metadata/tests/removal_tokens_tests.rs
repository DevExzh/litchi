use super::*;

#[test]
fn combined_removal_and_save_tokens_is_one_raw_preserving_transition() {
    let selector = ComponentSelector::new(1, "a.iwa");
    let target = ComponentSelector::new(2, "b.iwa");
    let uuid = UuidBits::new(10, 20);
    let mut selected = component(1, "a.iwa", None, &[(5, uuid)], &[(6, 2, Some(5), Some(0))]);
    put_varint_field(&mut selected, 12, 536);
    let selected_unknown = [0x90, 0x03, 0x81, 0x00];
    selected.extend_from_slice(&selected_unknown);
    let untouched = component(2, "b.iwa", None, &[], &[]);
    let mut source = metadata(10, &[selected.clone(), untouched.clone()], &[]);
    put_varint_field(&mut source, 8, 536);

    let uuids = [ObjectUuidRemoval::new(selector, 5, uuid)];
    let externals = [ExternalReferenceRemoval::new(
        selector,
        target,
        5,
        Some(false),
    )];
    let removals = RemovalBatch::new(10, &uuids, &externals, &[]);
    let save_tokens = SaveTokenBatch::new(core::slice::from_ref(&selector));
    let batch = RemovalSaveTokenBatch::new(removals, save_tokens);
    let allocations = output_allocations();
    let output =
        rewrite_package_metadata_removals_and_save_tokens(&source, batch, options(&source))
            .unwrap();

    assert_eq!(output.report().removals(), 2);
    assert_eq!(output.report().additions(), 0);
    assert_eq!(output.report().components_changed(), 1);
    assert_eq!(output.report().output_bytes(), output.bytes().len());
    assert_eq!(output.report().retained_bytes(), output.bytes().len());
    assert_eq!(output_allocations(), allocations + 1);
    assert_eq!(scalar_values(output.bytes(), 8), vec![537]);
    assert_eq!(component_scalar_values(output.bytes(), 1, 12), vec![537]);
    assert!(
        output
            .bytes()
            .windows(selected_unknown.len())
            .any(|window| { window == selected_unknown })
    );
    assert!(
        output
            .bytes()
            .windows(untouched.len())
            .any(|window| { window == untouched })
    );
    assert!(
        !output
            .bytes()
            .windows(uuid_entry(5, uuid).len())
            .any(|window| { window == uuid_entry(5, uuid) })
    );
    assert!(
        !output
            .bytes()
            .windows(external_reference(2, Some(5), Some(0)).len())
            .any(|window| window == external_reference(2, Some(5), Some(0)))
    );
    let limited = RewriteOptions::new(
        source.len(),
        output.report().output_bytes() - 1,
        output.report().fields(),
        output.report().work_bytes(),
        output.report().max_depth(),
        output.report().components_scanned(),
        output.report().references_scanned(),
        output.report().removals(),
    );
    let allocations = output_allocations();
    assert!(matches!(
        rewrite_package_metadata_removals_and_save_tokens(&source, batch, limited)
            .unwrap_err()
            .resource_limit(),
        Some(RewriteLimit::OutputBytes { .. })
    ));
    assert_eq!(output_allocations(), allocations);
}

#[test]
fn combined_removal_and_save_tokens_can_release_watermark() {
    let selector = ComponentSelector::new(1, "a.iwa");
    let uuid = UuidBits::new(10, 20);
    let mut selected = component(1, "a.iwa", None, &[(5, uuid)], &[]);
    put_varint_field(&mut selected, 12, 5);
    let mut source = token_metadata(10, Some(5), &[selected], &[]);
    source.extend_from_slice(&[0xd0, 0x05, 0x07]);

    let uuid_removals = [ObjectUuidRemoval::new(selector, 5, uuid)];
    let removals =
        RemovalBatch::new(10, &uuid_removals, &[], &[]).with_new_last_object_identifier(7);
    let save_tokens = SaveTokenBatch::new(core::slice::from_ref(&selector));
    let batch = RemovalSaveTokenBatch::new(removals, save_tokens);
    let output =
        rewrite_package_metadata_removals_and_save_tokens(&source, batch, options(&source))
            .unwrap();

    assert_eq!(scalar_values(output.bytes(), 1), vec![7]);
    assert_eq!(scalar_values(output.bytes(), 8), vec![6]);
    assert_eq!(component_scalar_values(output.bytes(), 1, 12), vec![6]);
    assert!(
        !output
            .bytes()
            .windows(uuid_entry(5, uuid).len())
            .any(|window| { window == uuid_entry(5, uuid) })
    );
    assert!(output.bytes().ends_with(&[0xd0, 0x05, 0x07]));
}

#[test]
fn removal_transition_requires_mutation_sources_and_allows_token_only_components() {
    let a = ComponentSelector::new(1, "a.iwa");
    let b = ComponentSelector::new(2, "b.iwa");
    let uuid = UuidBits::new(10, 20);
    let mut selected = component(1, "a.iwa", None, &[(5, uuid)], &[]);
    put_varint_field(&mut selected, 12, 5);
    let mut other = component(2, "b.iwa", None, &[], &[]);
    put_varint_field(&mut other, 12, 5);
    let mut source = metadata(10, &[selected, other], &[]);
    put_varint_field(&mut source, 8, 5);
    let uuid_removals = [ObjectUuidRemoval::new(a, 5, uuid)];
    let removals = RemovalBatch::new(10, &uuid_removals, &[], &[]);

    let missing_selectors = [b];
    let missing = RemovalSaveTokenBatch::new(removals, SaveTokenBatch::new(&missing_selectors));
    assert_eq!(
        reason(
            rewrite_package_metadata_removals_and_save_tokens(&source, missing, options(&source),)
                .unwrap_err()
        ),
        InvalidReason::ComponentMismatch
    );

    let extra_selectors = [a, b];
    let extra = RemovalSaveTokenBatch::new(removals, SaveTokenBatch::new(&extra_selectors));
    let output =
        rewrite_package_metadata_removals_and_save_tokens(&source, extra, options(&source))
            .unwrap();
    assert_eq!(component_scalar_values(output.bytes(), 1, 12), vec![6]);
    assert_eq!(component_scalar_values(output.bytes(), 2, 12), vec![6]);
}

#[test]
fn combined_root_map_and_uuid_removal_updates_only_selected_token() {
    let selector = ComponentSelector::new(1, "a.iwa");
    let uuid = UuidBits::new(10, 20);
    let mut selected = component(1, "a.iwa", None, &[(80, uuid)], &[]);
    put_varint_field(&mut selected, 12, 5);
    let untouched = component(2, "b.iwa", None, &[], &[]);
    let mut source = metadata(10, &[selected.clone(), untouched.clone()], &[]);
    put_varint_field(&mut source, 8, 5);
    let map_reference = root_data_metadata_reference(80, Some(7), Some(1), false);
    let mut map_field = Vec::new();
    bytes_field(&mut map_field, 10, &map_reference);
    source.extend_from_slice(&map_field);

    let uuid_removals = [ObjectUuidRemoval::new(selector, 80, uuid)];
    let removals = RemovalBatch::new(10, &uuid_removals, &[], &[])
        .with_data_metadata_map(DataMetadataMapRemoval::new(80));
    let batch = RemovalSaveTokenBatch::new(
        removals,
        SaveTokenBatch::new(core::slice::from_ref(&selector)),
    );
    let output =
        rewrite_package_metadata_removals_and_save_tokens(&source, batch, options(&source))
            .unwrap();

    assert_eq!(output.report().removals(), 2);
    assert_eq!(output.report().components_changed(), 1);
    assert_eq!(scalar_values(output.bytes(), 8), vec![6]);
    assert_eq!(component_scalar_values(output.bytes(), 1, 12), vec![6]);
    assert!(
        !output
            .bytes()
            .windows(map_field.len())
            .any(|window| window == map_field)
    );
    assert!(
        !output
            .bytes()
            .windows(uuid_entry(80, uuid).len())
            .any(|window| { window == uuid_entry(80, uuid) })
    );
    assert!(
        output
            .bytes()
            .windows(untouched.len())
            .any(|window| window == untouched)
    );
    // Root field 1 remains the source framing/value, despite both the
    // root edge and selected UUID registry entry being removed.
    assert!(
        output
            .bytes()
            .windows(2)
            .any(|window| window == [0x08, 0x0a])
    );
}

#[test]
fn combined_transition_rejects_unknown_fields_in_removed_nested_records() {
    let selector = ComponentSelector::new(1, "a.iwa");
    let target = ComponentSelector::new(2, "b.iwa");
    let uuid = UuidBits::new(10, 20);

    let mut external = external_reference(2, Some(5), Some(0));
    put_varint_field(&mut external, 30, 99);
    let mut current = component(1, "a.iwa", None, &[], &[]);
    bytes_field(&mut current, 6, &external);
    let mut target_component = component(2, "b.iwa", None, &[(5, uuid)], &[]);
    put_varint_field(&mut target_component, 12, 5);
    let mut source = metadata(10, &[current, target_component], &[]);
    put_varint_field(&mut source, 8, 5);
    let external_removal = [ExternalReferenceRemoval::new(
        selector,
        target,
        5,
        Some(false),
    )];
    let removals = RemovalBatch::new(10, &[], &external_removal, &[]);
    let batch = RemovalSaveTokenBatch::new(
        removals,
        SaveTokenBatch::new(core::slice::from_ref(&selector)),
    );
    assert_eq!(
        reason(
            rewrite_package_metadata_removals_and_save_tokens(&source, batch, options(&source),)
                .unwrap_err()
        ),
        InvalidReason::RemovalMismatch
    );

    let mut uuid_entry_bytes = uuid_entry(5, uuid);
    put_varint_field(&mut uuid_entry_bytes, 30, 99);
    let mut uuid_component = component(1, "a.iwa", None, &[], &[]);
    bytes_field(&mut uuid_component, 11, &uuid_entry_bytes);
    put_varint_field(&mut uuid_component, 12, 5);
    let mut uuid_source = metadata(10, &[uuid_component], &[]);
    put_varint_field(&mut uuid_source, 8, 5);
    let uuid_removal = [ObjectUuidRemoval::new(selector, 5, uuid)];
    let uuid_batch = RemovalSaveTokenBatch::new(
        RemovalBatch::new(10, &uuid_removal, &[], &[]),
        SaveTokenBatch::new(core::slice::from_ref(&selector)),
    );
    assert_eq!(
        reason(
            rewrite_package_metadata_removals_and_save_tokens(
                &uuid_source,
                uuid_batch,
                options(&uuid_source),
            )
            .unwrap_err()
        ),
        InvalidReason::RemovalMismatch
    );
}

#[test]
fn combined_transition_limits_each_metered_dimension_before_allocation() {
    let selector = ComponentSelector::new(1, "a.iwa");
    let target = ComponentSelector::new(2, "b.iwa");
    let uuid = UuidBits::new(10, 20);
    let mut current = component(1, "a.iwa", None, &[(5, uuid)], &[(6, 2, Some(5), Some(0))]);
    put_varint_field(&mut current, 12, 5);
    let mut target_component = component(2, "b.iwa", None, &[], &[]);
    put_varint_field(&mut target_component, 12, 5);
    let mut source = metadata(10, &[current, target_component], &[]);
    put_varint_field(&mut source, 8, 5);
    let uuids = [ObjectUuidRemoval::new(selector, 5, uuid)];
    let externals = [ExternalReferenceRemoval::new(
        selector,
        target,
        5,
        Some(false),
    )];
    let batch = RemovalSaveTokenBatch::new(
        RemovalBatch::new(10, &uuids, &externals, &[]),
        SaveTokenBatch::new(core::slice::from_ref(&selector)),
    );
    reset_work_charges();
    let baseline =
        rewrite_package_metadata_removals_and_save_tokens(&source, batch, options(&source))
            .unwrap();
    let report = baseline.report();
    assert_eq!(work_charges(), report.work_bytes());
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
    let allocations = output_allocations();
    reset_work_charges();
    let replay = rewrite_package_metadata_removals_and_save_tokens(&source, batch, exact)
        .expect("the report is a replayable aggregate budget");
    assert_eq!(replay.bytes(), baseline.bytes());
    assert_eq!(replay.report(), report);
    assert_eq!(work_charges(), replay.report().work_bytes());
    assert_eq!(output_allocations(), allocations + 1);

    let limited = [
        RewriteOptions::new(
            source.len(),
            report.output_bytes(),
            report.fields().saturating_sub(1),
            report.work_bytes(),
            report.max_depth(),
            report.components_scanned(),
            report.references_scanned(),
            report.removals(),
        ),
        RewriteOptions::new(
            source.len(),
            report.output_bytes(),
            report.fields(),
            report.work_bytes().saturating_sub(1),
            report.max_depth(),
            report.components_scanned(),
            report.references_scanned(),
            report.removals(),
        ),
        RewriteOptions::new(
            source.len(),
            report.output_bytes(),
            report.fields(),
            report.work_bytes(),
            report.max_depth(),
            report.components_scanned().saturating_sub(1),
            report.references_scanned(),
            report.removals(),
        ),
        RewriteOptions::new(
            source.len(),
            report.output_bytes(),
            report.fields(),
            report.work_bytes(),
            report.max_depth(),
            report.components_scanned(),
            report.references_scanned().saturating_sub(1),
            report.removals(),
        ),
        RewriteOptions::new(
            source.len(),
            report.output_bytes(),
            report.fields(),
            report.work_bytes(),
            report.max_depth().saturating_sub(1),
            report.components_scanned(),
            report.references_scanned(),
            report.removals(),
        ),
        RewriteOptions::new(
            source.len(),
            report.output_bytes(),
            report.fields(),
            report.work_bytes(),
            report.max_depth(),
            report.components_scanned(),
            report.references_scanned(),
            report.removals().saturating_sub(1),
        ),
    ];
    for options in limited {
        let before = output_allocations();
        let error = rewrite_package_metadata_removals_and_save_tokens(&source, batch, options)
            .expect_err("each max-minus-one dimension must fail in preflight");
        assert!(error.resource_limit().is_some());
        assert_eq!(output_allocations(), before);
    }
}

#[test]
fn combined_transition_adds_absent_tokens_and_rejects_hostile_removals() {
    let selector = ComponentSelector::new(1, "a.iwa");
    let uuid = UuidBits::new(10, 20);
    let mut selected = component(1, "a.iwa", None, &[(5, uuid)], &[]);
    put_varint_field(&mut selected, 12, 2);
    let untouched = component(2, "b.iwa", None, &[], &[]);
    let mut source = metadata(10, &[selected, untouched], &[]);
    put_varint_field(&mut source, 8, 0);
    let hostile_removals = [ObjectUuidRemoval::new(selector, 5, uuid)];
    let removals = RemovalBatch::new(10, &hostile_removals, &[], &[]);
    let batch = RemovalSaveTokenBatch::new(
        removals,
        SaveTokenBatch::new(core::slice::from_ref(&selector)),
    );
    let error = rewrite_package_metadata_removals_and_save_tokens(&source, batch, options(&source))
        .unwrap_err();
    assert_eq!(reason(error), InvalidReason::SaveTokenMismatch);

    let mut valid_source = metadata(10, &[component(1, "a.iwa", None, &[(5, uuid)], &[])], &[]);
    put_varint_field(&mut valid_source, 8, 0);
    let valid_entries = [ObjectUuidRemoval::new(selector, 5, uuid)];
    let valid_removals = RemovalBatch::new(10, &valid_entries, &[], &[]);
    let valid = rewrite_package_metadata_removals_and_save_tokens(
        &valid_source,
        RemovalSaveTokenBatch::new(
            valid_removals,
            SaveTokenBatch::new(core::slice::from_ref(&selector)),
        ),
        options(&valid_source),
    )
    .unwrap();
    assert_eq!(scalar_values(valid.bytes(), 8), vec![1]);
    assert_eq!(component_scalar_values(valid.bytes(), 1, 12), vec![1]);

    let versioned = component(9, "old.iwa", None, &[(5, uuid)], &[]);
    let mut hostile = metadata(
        10,
        &[component(1, "a.iwa", None, &[(5, uuid)], &[])],
        &[versioned],
    );
    put_varint_field(&mut hostile, 8, 0);
    let error = rewrite_package_metadata_removals_and_save_tokens(
        &hostile,
        RemovalSaveTokenBatch::new(
            valid_removals,
            SaveTokenBatch::new(core::slice::from_ref(&selector)),
        ),
        options(&hostile),
    )
    .unwrap_err();
    assert_eq!(reason(error), InvalidReason::VersionedRemoval);
}

#[test]
fn combined_absent_tokens_replay_exact_work_and_fields_before_allocation() {
    let selector = ComponentSelector::new(1, "a.iwa");
    let uuid = UuidBits::new(10, 20);
    let source = metadata(10, &[component(1, "a.iwa", None, &[(5, uuid)], &[])], &[]);
    let removals = [ObjectUuidRemoval::new(selector, 5, uuid)];
    let batch = RemovalSaveTokenBatch::new(
        RemovalBatch::new(10, &removals, &[], &[]),
        SaveTokenBatch::new(core::slice::from_ref(&selector)),
    );

    // This source omits both root field 8 and selected component field
    // 12.  The candidate therefore grows by two fields, and both
    // verification traversals must be covered by the exact report.
    reset_work_charges();
    let baseline =
        rewrite_package_metadata_removals_and_save_tokens(&source, batch, options(&source))
            .unwrap();
    let report = baseline.report();
    assert_eq!(work_charges(), report.work_bytes());
    assert_eq!(scalar_values(baseline.bytes(), 8), vec![1]);
    assert_eq!(component_scalar_values(baseline.bytes(), 1, 12), vec![1]);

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
    let allocations = output_allocations();
    let replay = rewrite_package_metadata_removals_and_save_tokens(&source, batch, exact)
        .expect("absent-token report must be replayable at exact limits");
    assert_eq!(replay.bytes(), baseline.bytes());
    assert_eq!(replay.report(), report);
    assert_eq!(work_charges(), report.work_bytes());
    assert_eq!(output_allocations(), allocations + 1);

    for (fields, work) in [
        (report.fields().saturating_sub(1), report.work_bytes()),
        (report.fields(), report.work_bytes().saturating_sub(1)),
    ] {
        let limited = RewriteOptions::new(
            source.len(),
            report.output_bytes(),
            fields,
            work,
            report.max_depth(),
            report.components_scanned(),
            report.references_scanned(),
            report.removals(),
        );
        let before = output_allocations();
        let error = rewrite_package_metadata_removals_and_save_tokens(&source, batch, limited)
            .expect_err("max-minus-one candidate budget must fail before allocation");
        assert!(error.resource_limit().is_some());
        assert_eq!(output_allocations(), before);
    }
}

#[test]
fn prepared_removals_and_save_tokens_replay_exact_execution_limits_before_allocation() {
    let first = ComponentSelector::new(1, "a.iwa");
    let second = ComponentSelector::new(2, "b.iwa");
    let first_uuid = UuidBits::new(10, 20);
    let second_uuid = UuidBits::new(30, 40);
    let mut first_component = component(1, "a.iwa", None, &[(5, first_uuid)], &[]);
    let mut second_component = component(2, "b.iwa", None, &[(6, second_uuid)], &[]);
    put_varint_field(&mut first_component, 12, 5);
    put_varint_field(&mut second_component, 12, 5);
    let mut source = metadata(10, &[first_component, second_component], &[]);
    put_varint_field(&mut source, 8, 5);
    let uuid_removals = [
        ObjectUuidRemoval::new(first, 5, first_uuid),
        ObjectUuidRemoval::new(second, 6, second_uuid),
    ];
    let removals = RemovalBatch::new(10, &uuid_removals, &[], &[]);
    let selectors = [first, second];
    let batch = RemovalSaveTokenBatch::new(removals, SaveTokenBatch::new(&selectors));

    let baseline =
        rewrite_package_metadata_removals_and_save_tokens(&source, batch, options(&source))
            .unwrap();
    let allocations_before = output_allocations();
    let prepared =
        prepare_package_metadata_removals_and_save_tokens(&source, batch, options(&source))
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
            prepare_package_metadata_removals_and_save_tokens(&source, batch, options(&source))
                .unwrap();
        let requirements = prepared.execution_requirements();
        let mut limits = requirements.exact_limits();
        let nonzero = match axis {
            0 => requirements.output_bytes() != 0,
            1 => requirements.fields() != 0,
            2 => requirements.work_bytes() != 0,
            3 => requirements.components() != 0,
            4 => requirements.references() != 0,
            5 => requirements.allocations() != 0,
            6 => requirements.retained_bytes() != 0,
            _ => requirements.scratch_bytes() != 0,
        };
        if !nonzero {
            continue;
        }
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
