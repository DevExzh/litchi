use super::*;

#[test]
fn rewrite_is_raw_preserving_and_verified() {
    let a = component(1, "a-old", Some("a.iwa"), &[], &[]);
    let b = component(2, "b.iwa", None, &[], &[]);
    let versioned = component(8, "old.iwa", None, &[(7, UuidBits::new(3, 4))], &[]);
    let source = metadata(10, &[b, a.clone()], core::slice::from_ref(&versioned));
    let a_selector = ComponentSelector::new(1, "a.iwa");
    let b_selector = ComponentSelector::new(2, "b.iwa");
    let uuids = [ObjectUuidAddition::new(
        a_selector,
        11,
        UuidBits::new(100, 200),
    )];
    let references = [ExternalReferenceAddition::new(
        a_selector,
        b_selector,
        11,
        Some(false),
    )];
    let output = rewrite_package_metadata(
        &source,
        Batch::new(10, 11, &uuids, &references),
        options(&source),
    )
    .unwrap();
    assert_eq!(output.report().input_bytes(), source.len());
    assert_eq!(output.report().output_bytes(), output.bytes().len());
    assert_eq!(output.report().components_changed(), 1);
    assert_eq!(output.report().additions(), 2);
    assert_eq!(output.report().retained_bytes(), output.bytes().len());
    assert!(output.bytes().windows(a.len()).any(|window| window == a));
    assert!(
        output
            .bytes()
            .windows(versioned.len())
            .any(|window| window == versioned)
    );

    let mut facts = Facts::default();
    let inspection =
        inspect_package_metadata_with_visitor(output.bytes(), options(output.bytes()), &mut facts)
            .unwrap();
    assert_eq!(inspection.last_object_identifier(), 11);
    assert!(
        facts
            .uuids
            .contains(&(1, 11, UuidBits::new(100, 200), true))
    );
    assert!(
        facts
            .references
            .contains(&(1, 2, Some(11), Some(false), false, false))
    );
}

#[test]
fn rewrite_exact_work_excludes_current_additions_from_versioned_components() {
    let selector = ComponentSelector::new(1, "document.iwa");
    let current = component(1, "document.iwa", None, &[], &[]);
    // A versioned component may carry the same identity as the current
    // component.  It remains source-authoritative while the current
    // component receives the new registry entry.
    let versioned = component(
        1,
        "document.iwa",
        None,
        &[(901, UuidBits::new(90, 91))],
        &[],
    );
    let source = metadata(1_000, &[current], std::slice::from_ref(&versioned));
    let additions = [ObjectUuidAddition::new(
        selector,
        1_001,
        UuidBits::new(100, 101),
    )];

    reset_work_charges();
    let output = rewrite_package_metadata(
        &source,
        Batch::new(1_000, 1_001, &additions, &[]),
        options(&source),
    )
    .expect("current-only additions must verify with a versioned twin");
    assert_eq!(work_charges(), output.report().work_bytes());
    assert!(
        output
            .bytes()
            .windows(versioned.len())
            .any(|window| window == versioned)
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
    reset_work_charges();
    let replay =
        rewrite_package_metadata(&source, Batch::new(1_000, 1_001, &additions, &[]), exact)
            .expect("the exact aggregate work report must be replayable");
    assert_eq!(replay.bytes(), output.bytes());
    assert_eq!(replay.report(), report);
    assert_eq!(work_charges(), report.work_bytes());
}

#[test]
fn exact_selector_and_global_collision_rules_fail_closed() {
    let a = component(1, "a.iwa", None, &[], &[(6, 2, Some(9), Some(0))]);
    let b = component(2, "b.iwa", None, &[], &[]);
    let alias = component(3, "b.iwa", None, &[], &[]);
    let versioned = component(8, "old.iwa", None, &[(7, UuidBits::new(3, 4))], &[]);
    let source = metadata(10, &[a, b], &[versioned]);
    let source_selector = ComponentSelector::new(1, "a.iwa");
    let target_selector = ComponentSelector::new(2, "b.iwa");

    let uuid_collision = [ObjectUuidAddition::new(
        source_selector,
        11,
        UuidBits::new(3, 4),
    )];
    assert_eq!(
        reason(
            rewrite_package_metadata(
                &source,
                Batch::new(10, 11, &uuid_collision, &[]),
                options(&source)
            )
            .unwrap_err()
        ),
        InvalidReason::ExistingUuidCollision
    );

    let same = [ExternalReferenceAddition::new(
        source_selector,
        target_selector,
        9,
        Some(false),
    )];
    assert_eq!(
        reason(
            rewrite_package_metadata(&source, Batch::new(10, 11, &[], &same), options(&source))
                .unwrap_err()
        ),
        InvalidReason::ExistingReferenceCollision
    );
    let conflicting = [ExternalReferenceAddition::new(
        source_selector,
        target_selector,
        9,
        Some(true),
    )];
    assert_eq!(
        reason(
            rewrite_package_metadata(
                &source,
                Batch::new(10, 11, &[], &conflicting),
                options(&source)
            )
            .unwrap_err()
        ),
        InvalidReason::ConflictingWeakness
    );

    let aliased_source = metadata(
        10,
        &[
            component(1, "a.iwa", None, &[], &[]),
            component(2, "b.iwa", None, &[], &[]),
            alias,
        ],
        &[],
    );
    assert_eq!(
        reason(
            rewrite_package_metadata(
                &aliased_source,
                Batch::new(10, 11, &[], &conflicting),
                options(&aliased_source)
            )
            .unwrap_err()
        ),
        InvalidReason::ComponentMismatch
    );
}

#[test]
fn malformed_and_hostile_records_are_rejected_atomically() {
    let mut noncanonical = metadata(10, &[], &[]);
    let last = noncanonical.iter().position(|byte| *byte == 0x08).unwrap();
    noncanonical.splice(last..=last + 1, [0x08, 0x8a, 0x00]);
    let mut facts = Facts::default();
    assert_eq!(
        reason(
            inspect_package_metadata_with_visitor(
                &noncanonical,
                options(&noncanonical),
                &mut facts
            )
            .unwrap_err()
        ),
        InvalidReason::MalformedWire
    );

    let mut duplicate_last = metadata(10, &[], &[]);
    put_varint_field(&mut duplicate_last, 1, 10);
    assert_eq!(
        reason(
            inspect_package_metadata_with_visitor(
                &duplicate_last,
                options(&duplicate_last),
                &mut Facts::default()
            )
            .unwrap_err()
        ),
        InvalidReason::MalformedWire
    );

    let mut duplicate_save_token = metadata(10, &[], &[]);
    put_varint_field(&mut duplicate_save_token, 8, 7);
    put_varint_field(&mut duplicate_save_token, 8, 8);
    assert_eq!(
        reason(
            inspect_package_metadata_with_visitor(
                &duplicate_save_token,
                options(&duplicate_save_token),
                &mut Facts::default()
            )
            .unwrap_err()
        ),
        InvalidReason::MalformedWire
    );

    let bad_bool = component(1, "a.iwa", None, &[], &[(6, 2, Some(9), Some(2))]);
    let malformed = metadata(10, &[bad_bool], &[]);
    assert_eq!(
        reason(
            inspect_package_metadata_with_visitor(
                &malformed,
                options(&malformed),
                &mut Facts::default()
            )
            .unwrap_err()
        ),
        InvalidReason::MalformedWire
    );
}

#[test]
fn aggregate_limits_are_inclusive_and_max_minus_one_is_typed() {
    let source = metadata(
        10,
        &[
            component(1, "a.iwa", None, &[], &[]),
            component(2, "b.iwa", None, &[], &[]),
        ],
        &[],
    );
    let source_selector = ComponentSelector::new(1, "a.iwa");
    let target_selector = ComponentSelector::new(2, "b.iwa");
    let uuids = [ObjectUuidAddition::new(
        source_selector,
        11,
        UuidBits::new(5, 6),
    )];
    let references = [ExternalReferenceAddition::new(
        source_selector,
        target_selector,
        11,
        None,
    )];
    let batch = Batch::new(10, 11, &uuids, &references);
    let baseline = rewrite_package_metadata(&source, batch, options(&source)).unwrap();
    let report = baseline.report();
    assert_eq!(
        rewrite_package_metadata(&source, batch, exact_options(&source, report))
            .unwrap()
            .report(),
        report
    );

    let limits = [
        (
            RewriteOptions::new(
                source.len() - 1,
                report.output_bytes(),
                report.fields(),
                report.work_bytes(),
                report.max_depth(),
                report.components_scanned(),
                report.references_scanned(),
                report.additions(),
            ),
            "input",
        ),
        (
            RewriteOptions::new(
                source.len(),
                report.output_bytes() - 1,
                report.fields(),
                report.work_bytes(),
                report.max_depth(),
                report.components_scanned(),
                report.references_scanned(),
                report.additions(),
            ),
            "output",
        ),
        (
            RewriteOptions::new(
                source.len(),
                report.output_bytes(),
                report.fields() - 1,
                report.work_bytes(),
                report.max_depth(),
                report.components_scanned(),
                report.references_scanned(),
                report.additions(),
            ),
            "fields",
        ),
        (
            RewriteOptions::new(
                source.len(),
                report.output_bytes(),
                report.fields(),
                report.work_bytes() - 1,
                report.max_depth(),
                report.components_scanned(),
                report.references_scanned(),
                report.additions(),
            ),
            "work",
        ),
        (
            RewriteOptions::new(
                source.len(),
                report.output_bytes(),
                report.fields(),
                report.work_bytes(),
                report.max_depth(),
                report.components_scanned() - 1,
                report.references_scanned(),
                report.additions(),
            ),
            "components",
        ),
        (
            RewriteOptions::new(
                source.len(),
                report.output_bytes(),
                report.fields(),
                report.work_bytes(),
                report.max_depth(),
                report.components_scanned(),
                report.references_scanned() - 1,
                report.additions(),
            ),
            "references",
        ),
        (
            RewriteOptions::new(
                source.len(),
                report.output_bytes(),
                report.fields(),
                report.work_bytes(),
                report.max_depth(),
                report.components_scanned(),
                report.references_scanned(),
                report.additions() - 1,
            ),
            "additions",
        ),
    ];
    for (limited, label) in limits {
        let allocations_before = output_allocations();
        let error = rewrite_package_metadata(&source, batch, limited).unwrap_err();
        assert!(error.resource_limit().is_some(), "missing {label} limit");
        assert_eq!(
            output_allocations(),
            allocations_before,
            "{label} limit reached the output allocation"
        );
    }
}

#[test]
fn prepared_rewrite_is_output_free_and_execute_limits_precede_candidate() {
    let source = metadata(
        10,
        &[
            component(1, "a.iwa", None, &[], &[]),
            component(2, "b.iwa", None, &[], &[]),
        ],
        &[],
    );
    let additions = [ObjectUuidAddition::new(
        ComponentSelector::new(1, "a.iwa"),
        11,
        UuidBits::new(5, 6),
    )];
    let batch = Batch::new(10, 11, &additions, &[]);
    let allocations_before = output_allocations();
    let prepared = prepare_package_metadata_rewrite(&source, batch, options(&source)).unwrap();
    assert_eq!(prepared.prepare_report().output_bytes(), 0);
    assert_eq!(prepared.prepare_report().retained_bytes(), 0);
    assert_eq!(output_allocations(), allocations_before);
    let requirements = prepared.execution_requirements();
    assert!(requirements.output_bytes() != 0);
    assert!(requirements.allocations() != 0);

    let mut limited = requirements.exact_limits();
    limited.max_output_bytes -= 1;
    assert!(
        prepared
            .execute(limited)
            .unwrap_err()
            .resource_limit()
            .is_some()
    );
    assert_eq!(output_allocations(), allocations_before);

    for axis in 0..4 {
        let prepared = prepare_package_metadata_rewrite(&source, batch, options(&source)).unwrap();
        let requirements = prepared.execution_requirements();
        let mut limited = requirements.exact_limits();
        match axis {
            0 => limited.max_allocations -= 1,
            1 => limited.max_retained_bytes -= 1,
            2 => limited.max_scratch_bytes -= 1,
            _ => limited.max_work_bytes -= 1,
        }
        let before = output_allocations();
        assert!(prepared.execute(limited).is_err());
        assert_eq!(output_allocations(), before);
    }

    let prepared = prepare_package_metadata_rewrite(&source, batch, options(&source)).unwrap();
    let requirements = prepared.execution_requirements();
    let output = prepared.execute(requirements.exact_limits()).unwrap();
    assert_eq!(output.report().output_bytes(), output.bytes().len());
    assert_eq!(output.report().retained_bytes(), output.bytes().len());
    assert_eq!(output.report().allocations(), requirements.allocations());
}
