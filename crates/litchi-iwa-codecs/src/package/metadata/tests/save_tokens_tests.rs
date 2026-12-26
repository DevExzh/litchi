use super::*;

#[test]
fn save_tokens_update_selected_current_components_and_preserve_aliases() {
    let selected = token_component(1, "a.iwa", Some(536), true, true);
    let unselected = token_component(2, "b.iwa", Some(500), false, true);
    let versioned = token_component(1, "old.iwa", Some(536), false, true);
    let source = token_metadata(
        77,
        Some(536),
        &[selected.clone(), unselected.clone()],
        core::slice::from_ref(&versioned),
    );
    let selector = ComponentSelector::new(1, "a.iwa");
    let output = rewrite_package_metadata_save_tokens(
        &source,
        SaveTokenBatch::new(core::slice::from_ref(&selector)),
        options(&source),
    )
    .unwrap();
    assert_eq!(scalar_values(output.bytes(), 8), vec![537]);
    assert_eq!(component_scalar_values(output.bytes(), 1, 12), vec![537]);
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
            .windows(4)
            .any(|window| { window == [0x90, 0x03, 0x81, 0x00] })
    );
    assert!(
        output
            .bytes()
            .windows(6)
            .any(|window| window == [0x9b, 0x03, 0x08, 0x00, 0x9c, 0x03])
    );
    assert_eq!(output.report().components_changed(), 1);
}

#[test]
fn save_tokens_add_absent_fields_and_preserve_last_identifier_raw_bytes() {
    let component = token_component(1, "a.iwa", None, false, false);
    let source = token_metadata(77, None, core::slice::from_ref(&component), &[]);
    let selector = ComponentSelector::new(1, "a.iwa");
    let output = rewrite_package_metadata_save_tokens(
        &source,
        SaveTokenBatch::new(core::slice::from_ref(&selector)),
        options(&source),
    )
    .unwrap();
    assert_eq!(scalar_values(output.bytes(), 8), vec![1]);
    assert!(
        output
            .bytes()
            .windows(2)
            .any(|window| { window == [0x60, 0x01] })
    );
    assert!(
        output
            .bytes()
            .windows(2)
            .any(|window| { window == [0x08, 0x4d] })
    );
}

#[test]
fn save_tokens_reject_collisions_malformed_known_fields_and_overflow() {
    let component = token_component(1, "a.iwa", Some(5), false, false);
    let source = token_metadata(77, Some(5), core::slice::from_ref(&component), &[]);
    let selector = ComponentSelector::new(1, "a.iwa");
    let duplicate = [selector, selector];
    assert_eq!(
        reason(
            rewrite_package_metadata_save_tokens(
                &source,
                SaveTokenBatch::new(&duplicate),
                options(&source),
            )
            .unwrap_err()
        ),
        InvalidReason::DuplicateSelector
    );
    let versioned_only = token_metadata(
        77,
        Some(5),
        core::slice::from_ref(&component),
        &[token_component(9, "old.iwa", Some(5), false, false)],
    );
    assert_eq!(
        reason(
            rewrite_package_metadata_save_tokens(
                &versioned_only,
                SaveTokenBatch::new(core::slice::from_ref(&ComponentSelector::new(9, "old.iwa"))),
                options(&versioned_only),
            )
            .unwrap_err()
        ),
        InvalidReason::ComponentMismatch
    );
    let mut wrong_wire = source.clone();
    put_key(&mut wrong_wire, 8, 2);
    bytes_field(&mut wrong_wire, 8, &[1]);
    assert_eq!(
        reason(
            rewrite_package_metadata_save_tokens(
                &wrong_wire,
                SaveTokenBatch::new(core::slice::from_ref(&selector)),
                options(&wrong_wire),
            )
            .unwrap_err()
        ),
        InvalidReason::MalformedWire
    );
    let mut duplicate_token = source.clone();
    put_varint_field(&mut duplicate_token, 8, 5);
    assert_eq!(
        reason(
            rewrite_package_metadata_save_tokens(
                &duplicate_token,
                SaveTokenBatch::new(core::slice::from_ref(&selector)),
                options(&duplicate_token),
            )
            .unwrap_err()
        ),
        InvalidReason::DuplicateSaveToken
    );
    let too_new = token_metadata(
        77,
        Some(5),
        core::slice::from_ref(&token_component(1, "a.iwa", Some(6), false, false)),
        &[],
    );
    assert_eq!(
        reason(
            rewrite_package_metadata_save_tokens(
                &too_new,
                SaveTokenBatch::new(core::slice::from_ref(&selector)),
                options(&too_new),
            )
            .unwrap_err()
        ),
        InvalidReason::SaveTokenMismatch
    );
    let overflow = token_metadata(
        77,
        Some(u64::MAX),
        core::slice::from_ref(&token_component(1, "a.iwa", Some(u64::MAX), false, false)),
        &[],
    );
    assert_eq!(
        reason(
            rewrite_package_metadata_save_tokens(
                &overflow,
                SaveTokenBatch::new(core::slice::from_ref(&selector)),
                options(&overflow),
            )
            .unwrap_err()
        ),
        InvalidReason::SaveTokenOverflow
    );

    let empty = SaveTokenBatch::new(&[]);
    assert_eq!(
        reason(rewrite_package_metadata_save_tokens(&source, empty, options(&source)).unwrap_err()),
        InvalidReason::ComponentMismatch
    );

    let duplicate_id = token_metadata(
        77,
        Some(5),
        &[
            token_component(1, "a.iwa", Some(5), false, false),
            token_component(1, "b.iwa", Some(5), false, false),
        ],
        &[],
    );
    assert_eq!(
        reason(
            rewrite_package_metadata_save_tokens(
                &duplicate_id,
                SaveTokenBatch::new(core::slice::from_ref(&selector)),
                options(&duplicate_id),
            )
            .unwrap_err()
        ),
        InvalidReason::ComponentMismatch
    );
    let duplicate_locator = token_metadata(
        77,
        Some(5),
        &[
            token_component(1, "a.iwa", Some(5), false, false),
            token_component(2, "a.iwa", Some(5), false, false),
        ],
        &[],
    );
    assert_eq!(
        reason(
            rewrite_package_metadata_save_tokens(
                &duplicate_locator,
                SaveTokenBatch::new(core::slice::from_ref(&selector)),
                options(&duplicate_locator),
            )
            .unwrap_err()
        ),
        InvalidReason::ComponentMismatch
    );

    let explicit_locator_source = token_metadata(
        77,
        Some(5),
        core::slice::from_ref(&token_component_with_locator(
            1,
            "preferred.iwa",
            "effective.iwa",
            Some(5),
        )),
        &[],
    );
    let effective_selector = ComponentSelector::new(1, "effective.iwa");
    assert!(
        rewrite_package_metadata_save_tokens(
            &explicit_locator_source,
            SaveTokenBatch::new(core::slice::from_ref(&effective_selector)),
            options(&explicit_locator_source),
        )
        .is_ok()
    );
    let preferred_selector = ComponentSelector::new(1, "preferred.iwa");
    assert_eq!(
        reason(
            rewrite_package_metadata_save_tokens(
                &explicit_locator_source,
                SaveTokenBatch::new(core::slice::from_ref(&preferred_selector)),
                options(&explicit_locator_source),
            )
            .unwrap_err()
        ),
        InvalidReason::ComponentMismatch
    );

    let mut noncanonical_root = token_metadata(77, None, core::slice::from_ref(&component), &[]);
    put_key(&mut noncanonical_root, 8, 0);
    noncanonical_root.extend_from_slice(&[0x81, 0x00]);
    assert_eq!(
        reason(
            rewrite_package_metadata_save_tokens(
                &noncanonical_root,
                SaveTokenBatch::new(core::slice::from_ref(&selector)),
                options(&noncanonical_root),
            )
            .unwrap_err()
        ),
        InvalidReason::MalformedWire
    );

    let mut wrong_component = token_component(1, "a.iwa", None, false, false);
    bytes_field(&mut wrong_component, 12, &[1]);
    let wrong_component_source =
        token_metadata(77, Some(5), core::slice::from_ref(&wrong_component), &[]);
    assert_eq!(
        reason(
            rewrite_package_metadata_save_tokens(
                &wrong_component_source,
                SaveTokenBatch::new(core::slice::from_ref(&selector)),
                options(&wrong_component_source),
            )
            .unwrap_err()
        ),
        InvalidReason::MalformedWire
    );

    let mut noncanonical_component = token_component(1, "a.iwa", None, false, false);
    put_key(&mut noncanonical_component, 12, 0);
    noncanonical_component.extend_from_slice(&[0x81, 0x00]);
    let noncanonical_component_source = token_metadata(
        77,
        Some(5),
        core::slice::from_ref(&noncanonical_component),
        &[],
    );
    assert_eq!(
        reason(
            rewrite_package_metadata_save_tokens(
                &noncanonical_component_source,
                SaveTokenBatch::new(core::slice::from_ref(&selector)),
                options(&noncanonical_component_source),
            )
            .unwrap_err()
        ),
        InvalidReason::MalformedWire
    );

    let mut duplicate_component = token_component(1, "a.iwa", Some(5), false, false);
    put_varint_field(&mut duplicate_component, 12, 5);
    let duplicate_component_source = token_metadata(
        77,
        Some(5),
        core::slice::from_ref(&duplicate_component),
        &[],
    );
    assert_eq!(
        reason(
            rewrite_package_metadata_save_tokens(
                &duplicate_component_source,
                SaveTokenBatch::new(core::slice::from_ref(&selector)),
                options(&duplicate_component_source),
            )
            .unwrap_err()
        ),
        InvalidReason::DuplicateSaveToken
    );

    let mut grouped_component = token_component(1, "a.iwa", None, false, false);
    put_key(&mut grouped_component, 12, 3);
    put_varint_field(&mut grouped_component, 1, 0);
    put_key(&mut grouped_component, 12, 4);
    let grouped_component_source =
        token_metadata(77, Some(5), core::slice::from_ref(&grouped_component), &[]);
    assert_eq!(
        reason(
            rewrite_package_metadata_save_tokens(
                &grouped_component_source,
                SaveTokenBatch::new(core::slice::from_ref(&selector)),
                options(&grouped_component_source),
            )
            .unwrap_err()
        ),
        InvalidReason::MalformedWire
    );
}

#[test]
fn save_tokens_limits_fail_before_output_allocation() {
    let component = token_component(1, "a.iwa", Some(536), false, false);
    let versioned = token_component(1, "old.iwa", Some(536), false, true);
    let source = token_metadata(
        77,
        Some(536),
        core::slice::from_ref(&component),
        core::slice::from_ref(&versioned),
    );
    let selector = ComponentSelector::new(1, "a.iwa");
    let batch = SaveTokenBatch::new(core::slice::from_ref(&selector));
    let baseline = rewrite_package_metadata_save_tokens(&source, batch, options(&source)).unwrap();
    let report = baseline.report();
    assert_eq!(report.additions(), 0);
    assert_eq!(report.output_bytes(), baseline.bytes().len());
    assert_eq!(report.retained_bytes(), baseline.bytes().len());
    assert!(report.allocations() >= 3);
    let exact = RewriteOptions::new(
        source.len(),
        report.output_bytes(),
        report.fields(),
        report.work_bytes(),
        report.max_depth(),
        report.components_scanned(),
        report.references_scanned(),
        0,
    );
    let exact_output = rewrite_package_metadata_save_tokens(&source, batch, exact).unwrap();
    assert_eq!(exact_output.bytes(), baseline.bytes());
    let limited = RewriteOptions::new(
        source.len(),
        report.output_bytes() - 1,
        report.fields(),
        report.work_bytes(),
        report.max_depth(),
        report.components_scanned(),
        report.references_scanned(),
        0,
    );
    let allocations = output_allocations();
    let error = rewrite_package_metadata_save_tokens(&source, batch, limited).unwrap_err();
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
        0,
    );
    let allocations = output_allocations();
    let error = rewrite_package_metadata_save_tokens(&source, batch, work_limited).unwrap_err();
    assert!(matches!(
        error.resource_limit(),
        Some(RewriteLimit::Work { .. })
    ));
    assert_eq!(output_allocations(), allocations);

    for (fields, components, depth) in [
        (
            report.fields() - 1,
            report.components_scanned(),
            report.max_depth(),
        ),
        (
            report.fields(),
            report.components_scanned() - 1,
            report.max_depth(),
        ),
        (
            report.fields(),
            report.components_scanned(),
            report.max_depth() - 1,
        ),
    ] {
        let limited = RewriteOptions::new(
            source.len(),
            report.output_bytes(),
            fields,
            report.work_bytes(),
            depth,
            components,
            report.references_scanned(),
            0,
        );
        let allocations = output_allocations();
        let error = rewrite_package_metadata_save_tokens(&source, batch, limited).unwrap_err();
        assert!(error.resource_limit().is_some());
        assert_eq!(output_allocations(), allocations);
    }
}

#[test]
fn save_tokens_exact_work_includes_candidate_selector_matching() {
    let locators = [
        "a.iwa", "b.iwa", "c.iwa", "d.iwa", "e.iwa", "f.iwa", "g.iwa", "h.iwa",
    ];
    let components: Vec<Vec<u8>> = locators
        .iter()
        .enumerate()
        .map(|(index, locator)| {
            token_component((index + 1) as u64, locator, Some(536), false, false)
        })
        .collect();
    let selectors: Vec<ComponentSelector<'_>> = locators
        .iter()
        .enumerate()
        .map(|(index, locator)| ComponentSelector::new((index + 1) as u64, locator))
        .collect();
    let source = token_metadata(77, Some(536), &components, &[]);
    let batch = SaveTokenBatch::new(&selectors);
    reset_work_charges();
    let baseline = rewrite_package_metadata_save_tokens(&source, batch, options(&source)).unwrap();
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
        0,
    );
    reset_work_charges();
    let replay = rewrite_package_metadata_save_tokens(&source, batch, exact).unwrap();
    assert_eq!(replay.bytes(), baseline.bytes());
    assert_eq!(work_charges(), replay.report().work_bytes());

    let limited = RewriteOptions::new(
        source.len(),
        report.output_bytes(),
        report.fields(),
        report.work_bytes() - 1,
        report.max_depth(),
        report.components_scanned(),
        report.references_scanned(),
        0,
    );
    let allocations = output_allocations();
    let error = rewrite_package_metadata_save_tokens(&source, batch, limited).unwrap_err();
    assert!(matches!(
        error.resource_limit(),
        Some(RewriteLimit::Work { .. })
    ));
    assert_eq!(output_allocations(), allocations);
}

#[test]
fn prepared_save_tokens_replay_exact_execution_limits_before_allocation() {
    let component = token_component(1, "a.iwa", Some(536), false, false);
    let versioned = token_component(1, "old.iwa", Some(536), false, true);
    let source = token_metadata(
        77,
        Some(536),
        core::slice::from_ref(&component),
        core::slice::from_ref(&versioned),
    );
    let selector = ComponentSelector::new(1, "a.iwa");
    let batch = SaveTokenBatch::new(core::slice::from_ref(&selector));
    let baseline = rewrite_package_metadata_save_tokens(&source, batch, options(&source)).unwrap();
    let allocations_before = output_allocations();
    let prepared = prepare_package_metadata_save_tokens(&source, batch, options(&source)).unwrap();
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
            prepare_package_metadata_save_tokens(&source, batch, options(&source)).unwrap();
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
