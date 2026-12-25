use super::*;

#[test]
fn resolved_formula_owner_registry_has_independent_ceiling() {
    let context = FormulaWriteContext::new(7, 0, 0, 4, 4);
    let owners = [
        ResolvedFormulaWriteOwner::new(FormulaWriteOwnerUid::from_halves(1, 1), 8, 4, 4),
        ResolvedFormulaWriteOwner::new(FormulaWriteOwnerUid::from_halves(2, 2), 9, 4, 4),
        ResolvedFormulaWriteOwner::new(FormulaWriteOwnerUid::from_halves(3, 3), 10, 4, 4),
    ];
    let nodes = [FormulaWriteNode::Number(7.0)];
    let options = write_options(8 * 1024 * 1024, 1_000_000, 100_000_000, 1, 1_000_000, 16)
        .with_max_owner_entries(owners.len())
        .with_render_recursion_limit(256);
    let plan = plan_resolved_formula_archive(
        &nodes,
        context,
        &owners,
        FormulaWriteDependencyLimits::new(0, 0),
        options,
    )
    .expect("three resolved owners must not widen the one-node AST ceiling");
    assert_eq!(plan.requirements().nodes(), 1);
    let (output, report) = execute_formula_archive_plan(plan, options).unwrap();
    assert_eq!(report.requirements().nodes(), 1);
    assert!(!output.is_empty());

    let lowered_owner_options = options.with_max_owner_entries(2);
    let lowered_owner_plan = plan_resolved_formula_archive(
        &nodes,
        context,
        &owners,
        FormulaWriteDependencyLimits::new(0, 0),
        options,
    )
    .unwrap();
    let mut lowered_facts = WriteFacts::default();
    assert!(matches!(
        execute_formula_archive_plan_with_visitor(
            lowered_owner_plan,
            lowered_owner_options,
            &mut lowered_facts,
        )
        .unwrap_err()
        .resource_limit(),
        Some(DecodeLimit::Owners {
            observed: 3,
            maximum: 2,
        })
    ));
    assert!(lowered_facts.precedents.is_empty());
    assert!(lowered_facts.ranges.is_empty());

    let zero_owner_options = options.with_max_owner_entries(0);
    let zero_owner_plan = plan_resolved_formula_archive(
        &nodes,
        context,
        &[],
        FormulaWriteDependencyLimits::new(0, 0),
        zero_owner_options,
    )
    .unwrap();
    let mut zero_owner_facts = WriteFacts::default();
    let (zero_owner_output, _) = execute_formula_archive_plan_with_visitor(
        zero_owner_plan,
        zero_owner_options,
        &mut zero_owner_facts,
    )
    .unwrap();
    assert!(!zero_owner_output.is_empty());
    assert!(zero_owner_facts.precedents.is_empty());
    assert!(zero_owner_facts.ranges.is_empty());

    let too_many_nodes = [
        FormulaWriteNode::Number(1.0),
        FormulaWriteNode::Number(2.0),
        FormulaWriteNode::Binary(BinaryOperator::Add),
    ];
    assert!(matches!(
        plan_resolved_formula_archive(
            &too_many_nodes,
            context,
            &owners,
            FormulaWriteDependencyLimits::new(0, 0),
            options,
        )
        .unwrap_err()
        .resource_limit(),
        Some(DecodeLimit::Nodes {
            observed: 3,
            maximum: 1,
        })
    ));

    let too_few_owners = options.with_max_owner_entries(2);
    assert!(matches!(
        plan_resolved_formula_archive(
            &nodes,
            context,
            &owners,
            FormulaWriteDependencyLimits::new(0, 0),
            too_few_owners,
        )
        .unwrap_err()
        .resource_limit(),
        Some(DecodeLimit::Owners {
            observed: 3,
            maximum: 2,
        })
    ));
}

#[test]
fn resolved_read_entrypoints_recheck_owner_ceiling_before_callbacks() {
    let context = FormulaWriteContext::new(7, 0, 0, 4, 4);
    let owners = [
        ResolvedFormulaWriteOwner::new(FormulaWriteOwnerUid::from_halves(1, 1), 8, 4, 4),
        ResolvedFormulaWriteOwner::new(FormulaWriteOwnerUid::from_halves(2, 2), 9, 4, 4),
        ResolvedFormulaWriteOwner::new(FormulaWriteOwnerUid::from_halves(3, 3), 10, 4, 4),
    ];
    let write_options = broad_write_options().with_max_owner_entries(owners.len());
    let write_plan = plan_resolved_formula_archive(
        &[FormulaWriteNode::Number(7.0)],
        context,
        &owners,
        FormulaWriteDependencyLimits::new(0, 0),
        write_options,
    )
    .unwrap();
    let (source, _) = execute_formula_archive_plan(write_plan, write_options).unwrap();
    let registry = read_registry(&owners);
    let lowered = broad_write_options().with_max_owner_entries(2);

    let mut dependency_facts = ResolvedReadFacts::default();
    assert!(matches!(
        inspect_resolved_formula_dependencies_with_visitor(
            &source,
            context,
            &registry,
            lowered,
            &mut dependency_facts,
        )
        .unwrap_err()
        .resource_limit(),
        Some(DecodeLimit::Owners {
            observed: 3,
            maximum: 2,
        })
    ));
    assert!(dependency_facts.nodes.is_empty());
    assert!(dependency_facts.precedents.is_empty());
    assert!(dependency_facts.ranges.is_empty());

    let mut evaluator_facts = ResolvedReadFacts::default();
    assert!(matches!(
        decode_resolved_formula_archive_with_visitor(
            &source,
            context,
            &registry,
            lowered,
            &mut evaluator_facts,
        )
        .unwrap_err()
        .resource_limit(),
        Some(DecodeLimit::Owners {
            observed: 3,
            maximum: 2,
        })
    ));
    assert!(evaluator_facts.nodes.is_empty());
    assert!(evaluator_facts.precedents.is_empty());
    assert!(evaluator_facts.ranges.is_empty());

    let zero_context = FormulaWriteContext::new(7, 0, 0, 4, 4);
    let zero_options = broad_write_options().with_max_owner_entries(1);
    let zero_plan = plan_resolved_formula_archive(
        &[FormulaWriteNode::Number(7.0)],
        zero_context,
        &[],
        FormulaWriteDependencyLimits::new(0, 0),
        zero_options,
    )
    .unwrap();
    let (zero_source, _) = execute_formula_archive_plan(zero_plan, zero_options).unwrap();
    // A read registry includes the selected local owner even when there
    // are zero external owners; the one-entry ceiling is exact.
    let zero_local_owner = [ResolvedFormulaWriteOwner::new(
        FormulaWriteOwnerUid::from_halves(4, 4),
        7,
        4,
        4,
    )];
    let zero_registry = read_registry(&zero_local_owner);
    let mut zero_facts = ResolvedReadFacts::default();
    decode_resolved_formula_archive_with_visitor(
        &zero_source,
        zero_context,
        &zero_registry,
        zero_options,
        &mut zero_facts,
    )
    .unwrap();
    assert_eq!(zero_facts.nodes.len(), 1);
    assert!(zero_facts.precedents.is_empty());
    assert!(zero_facts.ranges.is_empty());
}
