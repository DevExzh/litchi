use super::*;

#[test]
fn resolved_local_cross_range_and_whole_axes_encode_and_stream_exact_facts() {
    let (context, owners) = resolved_context();
    let uid = owners[0].uid;
    let cases = [
        vec![FormulaWriteNode::ResolvedCellReference {
            owner: None,
            reference: FormulaWriteCellReference::new(2, 3, false, true),
        }],
        vec![FormulaWriteNode::ResolvedCellReference {
            owner: Some(uid),
            reference: FormulaWriteCellReference::new(1, 2, false, false),
        }],
        vec![FormulaWriteNode::ResolvedRange {
            owner: Some(uid),
            start: FormulaWriteCellReference::new(1, 1, false, false),
            end: FormulaWriteCellReference::new(2, 2, true, true),
        }],
        vec![FormulaWriteNode::WholeRows {
            owner: None,
            start: FormulaWriteAxisReference::new(1, false),
            end: FormulaWriteAxisReference::new(2, true),
        }],
        vec![FormulaWriteNode::WholeColumns {
            owner: Some(uid),
            start: FormulaWriteAxisReference::new(1, false),
            end: FormulaWriteAxisReference::new(2, true),
        }],
    ];
    for nodes in cases {
        let options = broad_write_options();
        let plan = plan_resolved_formula_archive(
            &nodes,
            context,
            &owners,
            FormulaWriteDependencyLimits::new(1_000, 10),
            options,
        )
        .unwrap();
        let requirements = plan.requirements();
        let mut facts = WriteFacts::default();
        let (output, report) =
            execute_formula_archive_plan_with_visitor(plan, options, &mut facts).unwrap();
        assert_eq!(output.len(), requirements.output_bytes());
        assert_eq!(output.capacity(), output.len());
        assert_eq!(facts.precedents.len(), requirements.precedent_count());
        assert_eq!(facts.ranges.len(), requirements.range_count());
        assert_eq!(report.requirements(), requirements);
    }
}

#[test]
fn resolved_writer_outputs_roundtrip_through_evaluator_and_dependency_readers() {
    let (context, external) = resolved_context();
    let uid = external[0].uid;
    let complete = [
        ResolvedFormulaWriteOwner::new(
            FormulaWriteOwnerUid::from_halves(1, 1),
            context.internal_owner,
            context.rows,
            context.columns,
        ),
        external[0],
    ];
    let registry = read_registry(&complete);
    let cases = [
        vec![FormulaWriteNode::Number(-0.0)],
        vec![FormulaWriteNode::Text("text")],
        vec![
            FormulaWriteNode::Text("a"),
            FormulaWriteNode::Text("b"),
            FormulaWriteNode::Binary(BinaryOperator::Concatenate),
        ],
        vec![FormulaWriteNode::Boolean(true)],
        vec![FormulaWriteNode::ResolvedCellReference {
            owner: None,
            reference: FormulaWriteCellReference::new(2, 3, false, true),
        }],
        vec![FormulaWriteNode::ResolvedCellReference {
            owner: Some(uid),
            reference: FormulaWriteCellReference::new(1, 2, false, false),
        }],
        vec![FormulaWriteNode::ResolvedRange {
            owner: None,
            start: FormulaWriteCellReference::new(2, 3, false, false),
            end: FormulaWriteCellReference::new(3, 4, true, true),
        }],
        vec![FormulaWriteNode::ResolvedRange {
            owner: Some(uid),
            start: FormulaWriteCellReference::new(1, 1, false, false),
            end: FormulaWriteCellReference::new(2, 2, true, true),
        }],
        vec![FormulaWriteNode::WholeRows {
            owner: None,
            start: FormulaWriteAxisReference::new(1, false),
            end: FormulaWriteAxisReference::new(2, true),
        }],
        vec![FormulaWriteNode::WholeRows {
            owner: Some(uid),
            start: FormulaWriteAxisReference::new(1, false),
            end: FormulaWriteAxisReference::new(2, true),
        }],
        vec![FormulaWriteNode::WholeColumns {
            owner: None,
            start: FormulaWriteAxisReference::new(1, false),
            end: FormulaWriteAxisReference::new(2, true),
        }],
        vec![FormulaWriteNode::WholeColumns {
            owner: Some(uid),
            start: FormulaWriteAxisReference::new(1, false),
            end: FormulaWriteAxisReference::new(2, true),
        }],
    ];
    for nodes in cases {
        let options = broad_write_options();
        let plan = plan_resolved_formula_archive(
            &nodes,
            context,
            &external,
            FormulaWriteDependencyLimits::new(1_000, 10),
            options,
        )
        .unwrap();
        let (output, _) = execute_formula_archive_plan(plan, options).unwrap();

        let mut evaluator = ResolvedReadFacts::default();
        let report = decode_resolved_formula_archive_with_visitor(
            &output,
            context,
            &registry,
            options,
            &mut evaluator,
        )
        .unwrap_or_else(|error| panic!("resolved evaluator refused {nodes:?}: {error:?}"));
        assert_eq!(report.node_count(), nodes.len());

        let mut dependencies = ResolvedReadFacts::default();
        let dependency_report = inspect_resolved_formula_dependencies_with_visitor(
            &output,
            context,
            &registry,
            options,
            &mut dependencies,
        )
        .unwrap_or_else(|error| panic!("resolved dependency refused {nodes:?}: {error:?}"));
        assert_eq!(dependencies.precedents, evaluator.precedents);
        assert_eq!(dependencies.ranges, evaluator.ranges);
        assert_eq!(
            dependency_report.precedent_count(),
            report.precedent_count()
        );
        assert_eq!(dependency_report.range_count(), report.range_count());
        assert_eq!(
            dependency_report.evaluator_supported(),
            !nodes.iter().any(|node| matches!(
                node,
                FormulaWriteNode::Text(_) | FormulaWriteNode::Binary(BinaryOperator::Concatenate)
            ))
        );
    }
}

#[test]
fn native_number_scales_are_equivalent_only_for_exact_decimal_values() {
    let (context, external) = resolved_context();
    let complete = [
        ResolvedFormulaWriteOwner::new(
            FormulaWriteOwnerUid::from_halves(1, 1),
            context.internal_owner,
            context.rows,
            context.columns,
        ),
        external[0],
    ];
    let registry = read_registry(&complete);
    let number = |value: f64, coefficient: u128, exponent: i32, sign: bool| {
        let encoded =
            coefficient | (((exponent + 6176) as u128) << 113) | (u128::from(sign) << 127);
        formula(&[node(17, |node| {
            fixed64(node, 4, value.to_bits());
            varint(node, 42, encoded as u64);
            varint(node, 43, (encoded >> 64) as u64);
        })])
    };
    for (value, coefficient, exponent, sign) in [
        (100.0, 100, 0, false),
        (100.0, 1, 2, false),
        (1.2, 1200, -3, false),
        (0.75, 75 * 10_u128.pow(32), -34, false),
        (0.0, 0, -2, false),
        (-0.0, 0, -1, true),
    ] {
        let wire = number(value, coefficient, exponent, sign);
        inspect_formula_archive(&wire, self::context(), options(&wire)).unwrap();
        let mut facts = ResolvedReadFacts::default();
        decode_resolved_formula_archive_with_visitor(
            &wire,
            context,
            &registry,
            broad_write_options(),
            &mut facts,
        )
        .unwrap();
        assert_eq!(
            facts.nodes,
            vec![FormulaNode::Number {
                bits: value.to_bits()
            }]
        );
    }
    for (value, coefficient, exponent, sign) in [
        (100.0, 101, 0, false),
        (100.0, 100, 1, false),
        (100.0, 100, 0, true),
        // This extra digit would disappear in a binary64 comparison.
        (1.0, 10_u128.pow(20) + 1, -20, false),
        (1.0, 10_u128.pow(34), -34, false),
        (0.0, 0, 0, true),
        (-0.0, 0, 0, false),
        (0.0, 1, -6176, false),
        (0.0, 0, 6112, false),
    ] {
        let wire = number(value, coefficient, exponent, sign);
        let mut facts = ResolvedReadFacts::default();
        let error = decode_resolved_formula_archive_with_visitor(
            &wire,
            context,
            &registry,
            broad_write_options(),
            &mut facts,
        )
        .unwrap_err();
        assert_eq!(reason(error), InvalidReason::InvalidScalar);
        assert!(facts.nodes.is_empty());
    }
}

#[test]
fn resolved_reader_accepts_only_legacy_or_exact_decimal_number_envelopes() {
    let (context, external) = resolved_context();
    let complete = [
        ResolvedFormulaWriteOwner::new(
            FormulaWriteOwnerUid::from_halves(1, 1),
            context.internal_owner,
            context.rows,
            context.columns,
        ),
        external[0],
    ];
    let registry = read_registry(&complete);
    let bits = 0.75f64.to_bits();
    let legacy = formula(&[node(17, |node| fixed64(node, 4, bits))]);
    let mut facts = ResolvedReadFacts::default();
    let report = decode_resolved_formula_archive_with_visitor(
        &legacy,
        context,
        &registry,
        broad_write_options(),
        &mut facts,
    )
    .unwrap();
    assert_eq!(report.node_count(), 1);
    assert_eq!(facts.nodes, vec![FormulaNode::Number { bits }]);

    for hostile in [
        formula(&[node(17, |node| {
            fixed64(node, 4, bits);
            varint(node, 42, 75);
        })]),
        formula(&[node(17, |node| {
            fixed64(node, 4, bits);
            varint(node, 43, 0x303c_0000_0000_0000);
        })]),
        formula(&[node(17, |node| {
            fixed64(node, 4, bits);
            varint(node, 42, 76);
            varint(node, 43, 0x303c_0000_0000_0000);
        })]),
    ] {
        let mut refused = ResolvedReadFacts::default();
        assert!(
            decode_resolved_formula_archive_with_visitor(
                &hostile,
                context,
                &registry,
                broad_write_options(),
                &mut refused,
            )
            .is_err()
        );
        assert!(refused.nodes.is_empty());
    }
}

#[test]
fn resolved_three_owner_lookup_work_is_reported_and_max_minus_one_preempts_callbacks() {
    let (context, external) = resolved_context();
    let uid = external[0].uid;
    let complete = [
        ResolvedFormulaWriteOwner::new(
            FormulaWriteOwnerUid::from_halves(1, 1),
            context.internal_owner,
            context.rows,
            context.columns,
        ),
        ResolvedFormulaWriteOwner::new(FormulaWriteOwnerUid::from_halves(2, 2), 8, 4, 4),
        external[0],
    ];
    let registry = read_registry(&complete);
    let nodes = [FormulaWriteNode::ResolvedCellReference {
        owner: Some(uid),
        reference: FormulaWriteCellReference::new(1, 2, false, false),
    }];
    let broad = broad_write_options();
    let plan = plan_resolved_formula_archive(
        &nodes,
        context,
        &external,
        FormulaWriteDependencyLimits::new(1, 0),
        broad,
    )
    .unwrap();
    let (output, _) = execute_formula_archive_plan(plan, broad).unwrap();
    let mut facts = ResolvedReadFacts::default();
    let report = decode_resolved_formula_archive_with_visitor(
        &output, context, &registry, broad, &mut facts,
    )
    .unwrap();
    assert_eq!(facts.precedents.len(), 1);

    let exact = write_options(
        output.len(),
        report.fields(),
        report.work(),
        complete.len(),
        report.text_bytes(),
        report.max_depth(),
    );
    let mut exact_facts = ResolvedReadFacts::default();
    decode_resolved_formula_archive_with_visitor(
        &output,
        context,
        &registry,
        exact,
        &mut exact_facts,
    )
    .unwrap();
    assert_eq!(exact_facts.precedents.len(), 1);

    let max_minus_one = write_options(
        output.len(),
        report.fields(),
        report.work() - 1,
        complete.len(),
        report.text_bytes(),
        report.max_depth(),
    );
    let mut refused = ResolvedReadFacts::default();
    assert!(matches!(
        decode_resolved_formula_archive_with_visitor(
            &output,
            context,
            &registry,
            max_minus_one,
            &mut refused,
        )
        .unwrap_err()
        .resource_limit(),
        Some(DecodeLimit::Work { .. })
    ));

    assert!(refused.nodes.is_empty());
    assert!(refused.precedents.is_empty());
    assert!(refused.ranges.is_empty());
}

#[test]
fn resolved_registry_plan_is_linear_exact_and_rejects_hostile_permutations() {
    fn owners(count: usize) -> (Vec<ResolvedFormulaWriteOwner>, Vec<usize>) {
        let mut owners = Vec::with_capacity(count);
        for index in 0..count {
            owners.push(ResolvedFormulaWriteOwner::new(
                FormulaWriteOwnerUid::from_halves(index as u64 + 1, 1),
                u32::try_from(count - index).unwrap(),
                2,
                2,
            ));
        }
        let internal_order = (0..count).rev().collect();
        (owners, internal_order)
    }
    let (four_owners, four_order) = owners(4_096);
    let (eight_owners, eight_order) = owners(8_192);
    let broad = broad_write_options();
    let four = plan_resolved_formula_read_registry(&four_owners, &four_order, broad)
        .unwrap()
        .requirements();
    let eight = plan_resolved_formula_read_registry(&eight_owners, &eight_order, broad)
        .unwrap()
        .requirements();
    assert_eq!(eight.owners(), four.owners() * 2);
    assert_eq!(four.retained_elements(), four.owners() * 2);
    assert_eq!(eight.retained_elements(), four.retained_elements() * 2);
    assert!(eight.retained_bytes() <= four.retained_bytes() * 2);
    assert!(eight.work() <= four.work() * 2);
    assert_eq!(four.allocations(), 2);
    assert_eq!(eight.allocations(), 2);

    let exact = write_options(
        usize::MAX,
        usize::MAX,
        four.work(),
        four.owners(),
        usize::MAX,
        16,
    );
    let plan = plan_resolved_formula_read_registry(&four_owners, &four_order, exact).unwrap();
    let registry = execute_resolved_formula_read_registry_plan(plan, exact).unwrap();
    assert_eq!(registry.requirements(), four);

    let execute_owner_max_minus_one = write_options(
        usize::MAX,
        usize::MAX,
        four.work(),
        four.owners() - 1,
        usize::MAX,
        16,
    );
    let plan = plan_resolved_formula_read_registry(&four_owners, &four_order, exact).unwrap();
    let error = match execute_resolved_formula_read_registry_plan(plan, execute_owner_max_minus_one)
    {
        Ok(_registry) => panic!("lowered owner ceiling must refuse before publication"),
        Err(error) => error,
    };
    assert!(matches!(
        error.resource_limit(),
        Some(DecodeLimit::Owners { .. })
    ));

    let plan = plan_resolved_formula_read_registry(&four_owners, &four_order, exact).unwrap();
    let execute_work_max_minus_one = write_options(
        usize::MAX,
        usize::MAX,
        four.work() - 1,
        four.owners(),
        usize::MAX,
        16,
    );
    let error = match execute_resolved_formula_read_registry_plan(plan, execute_work_max_minus_one)
    {
        Ok(_registry) => panic!("lowered work ceiling must refuse before publication"),
        Err(error) => error,
    };
    assert!(matches!(
        error.resource_limit(),
        Some(DecodeLimit::Work { .. })
    ));

    let max_minus_one = write_options(
        usize::MAX,
        usize::MAX,
        four.work() - 1,
        four.owners(),
        usize::MAX,
        16,
    );
    assert!(matches!(
        plan_resolved_formula_read_registry(&four_owners, &four_order, max_minus_one)
            .unwrap_err()
            .resource_limit(),
        Some(DecodeLimit::Work { .. })
    ));

    let (small, order) = owners(3);
    for hostile in [vec![0, 1], vec![0, 1, 3], vec![0, 0, 2], vec![0, 1, 2]] {
        assert!(plan_resolved_formula_read_registry(&small, &hostile, broad).is_err());
    }
    assert!(plan_resolved_formula_read_registry(&small, &order, broad).is_ok());
}

#[test]
fn resolved_shapes_have_exact_nested_field_and_depth_preflight() {
    let (context, owners) = resolved_context();
    let uid = owners[0].uid;
    let cases = [
        (
            vec![FormulaWriteNode::ResolvedCellReference {
                owner: None,
                reference: FormulaWriteCellReference::new(2, 3, false, true),
            }],
            9,
            4,
        ),
        (
            vec![FormulaWriteNode::ResolvedCellReference {
                owner: Some(uid),
                reference: FormulaWriteCellReference::new(1, 2, false, false),
            }],
            15,
            5,
        ),
        (
            vec![FormulaWriteNode::ResolvedRange {
                owner: Some(uid),
                start: FormulaWriteCellReference::new(1, 1, false, false),
                end: FormulaWriteCellReference::new(2, 2, true, true),
            }],
            24,
            5,
        ),
        (
            vec![FormulaWriteNode::WholeRows {
                owner: None,
                start: FormulaWriteAxisReference::new(1, false),
                end: FormulaWriteAxisReference::new(2, true),
            }],
            16,
            5,
        ),
        (
            vec![FormulaWriteNode::WholeColumns {
                owner: Some(uid),
                start: FormulaWriteAxisReference::new(1, false),
                end: FormulaWriteAxisReference::new(2, true),
            }],
            22,
            5,
        ),
    ];
    for (nodes, expected_fields, expected_depth) in cases {
        let broad = broad_write_options();
        let requirements = plan_resolved_formula_archive(
            &nodes,
            context,
            &owners,
            FormulaWriteDependencyLimits::new(1_000, 10),
            broad,
        )
        .unwrap()
        .requirements();
        assert_eq!(requirements.fields(), expected_fields);
        assert_eq!(requirements.max_depth(), expected_depth);

        let exact = write_options(
            requirements.output_bytes(),
            requirements.fields(),
            requirements.work_bytes(),
            requirements.nodes(),
            requirements.text_bytes(),
            requirements.max_depth(),
        );
        let plan = plan_resolved_formula_archive(
            &nodes,
            context,
            &owners,
            FormulaWriteDependencyLimits::new(1_000, 10),
            exact,
        )
        .unwrap();
        execute_formula_archive_plan(plan, exact).unwrap();

        let fields_max_minus_one = write_options(
            requirements.output_bytes(),
            requirements.fields() - 1,
            requirements.work_bytes(),
            requirements.nodes(),
            requirements.text_bytes(),
            requirements.max_depth(),
        );
        assert!(matches!(
            plan_resolved_formula_archive(
                &nodes,
                context,
                &owners,
                FormulaWriteDependencyLimits::new(1_000, 10),
                fields_max_minus_one,
            )
            .unwrap_err()
            .resource_limit(),
            Some(DecodeLimit::Fields { .. })
        ));

        let depth_max_minus_one = write_options(
            requirements.output_bytes(),
            requirements.fields(),
            requirements.work_bytes(),
            requirements.nodes(),
            requirements.text_bytes(),
            requirements.max_depth() - 1,
        );
        assert!(matches!(
            plan_resolved_formula_archive(
                &nodes,
                context,
                &owners,
                FormulaWriteDependencyLimits::new(1_000, 10),
                depth_max_minus_one,
            )
            .unwrap_err()
            .resource_limit(),
            Some(DecodeLimit::Nesting { .. })
        ));
    }
}

#[test]
fn resolved_negative_relative_range_is_sign_extended_canonical_int32() {
    let (context, owners) = resolved_context();
    let nodes = [FormulaWriteNode::ResolvedRange {
        owner: None,
        start: FormulaWriteCellReference::new(2, 3, false, false),
        end: FormulaWriteCellReference::new(3, 4, false, false),
    }];
    let options = broad_write_options();
    let plan = plan_resolved_formula_archive(
        &nodes,
        context,
        &owners,
        FormulaWriteDependencyLimits::new(4, 1),
        options,
    )
    .unwrap();
    let (output, _) = execute_formula_archive_plan(plan, options).unwrap();
    assert!(output.windows(11).any(|window| {
        window[0] == 0x08
            && window[1] == 0xfe
            && window[2..10].iter().all(|byte| *byte == 0xff)
            && window[10] == 0x01
    }));
}

#[test]
fn resolved_owner_authority_and_dependency_admission_fail_before_output() {
    let (context, _owners) = resolved_context();
    let second_uid = FormulaWriteOwnerUid::from_halves(2, 3);
    let duplicate_owner = [
        ResolvedFormulaWriteOwner::new(FormulaWriteOwnerUid::from_halves(1, 1), 9, 2, 2),
        ResolvedFormulaWriteOwner::new(second_uid, 9, 2, 2),
    ];
    assert!(
        plan_resolved_formula_archive(
            &[FormulaWriteNode::Number(1.0)],
            context,
            &duplicate_owner,
            FormulaWriteDependencyLimits::new(0, 0),
            broad_write_options(),
        )
        .is_err()
    );

    let nodes = [FormulaWriteNode::WholeRows {
        owner: None,
        start: FormulaWriteAxisReference::new(0, false),
        end: FormulaWriteAxisReference::new(19, false),
    }];
    let error = plan_resolved_formula_archive(
        &nodes,
        context,
        &[],
        FormulaWriteDependencyLimits::new(399, 1),
        broad_write_options(),
    )
    .unwrap_err();
    assert!(error.resource_limit().is_some());

    let capped = write_options(usize::MAX, usize::MAX, usize::MAX, 1, usize::MAX, 16);
    assert!(matches!(
        plan_resolved_formula_archive(
            &[FormulaWriteNode::Number(1.0)],
            context,
            &duplicate_owner,
            FormulaWriteDependencyLimits::new(0, 0),
            capped,
        )
        .unwrap_err()
        .resource_limit(),
        Some(DecodeLimit::Owners { .. })
    ));
    let owner_work_max_minus_one = write_options(usize::MAX, usize::MAX, 3, 2, usize::MAX, 16);
    assert!(matches!(
        plan_resolved_formula_archive(
            &[FormulaWriteNode::Number(1.0)],
            context,
            &duplicate_owner,
            FormulaWriteDependencyLimits::new(0, 0),
            owner_work_max_minus_one,
        )
        .unwrap_err()
        .resource_limit(),
        Some(DecodeLimit::Work { .. })
    ));
}
