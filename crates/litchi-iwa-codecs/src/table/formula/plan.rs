use super::{
    CATEGORY_TRANSLATION_FLAGS, DecodeError, DecodeLimit, DecodeOptions, FormulaWriteContext,
    FormulaWriteDependencyLimits, FormulaWriteDependencyVisitor, FormulaWriteNode,
    FormulaWritePlan, FormulaWriteReport, FormulaWriteRequirements, InvalidReason, MAX_DEPTH,
    ResolvedFormulaWriteOwner, ThunkStack, checked, contains_category, emit_formula_dependencies,
    encode_write_node_in, encoded_write_node_len_in, formula_dependency_counts,
    length_delimited_field_len, malformed, put_key, put_varint, reserve_formula_output,
    validate_canonical_formula_output, validate_owner_entries, validate_write_context,
    validate_write_node, validate_write_requirements, wire_node_requirements,
};

/// Validate and exactly size a canonical FormulaArchive without allocating.
///
/// The input must already be a complete postfix expression. The plan borrows
/// that slice, making mutation between planning and execution impossible in
/// safe Rust. Only root field 1 is emitted; optional host/translation fields
/// are contextual metadata and are not invented by this focused authoring
/// seam.
pub fn plan_formula_archive<'nodes, 'text>(
    nodes: &'nodes [FormulaWriteNode<'text>],
    options: DecodeOptions,
) -> Result<FormulaWritePlan<'nodes, 'text>, DecodeError> {
    plan_formula_archive_in(
        nodes,
        None,
        &[],
        FormulaWriteDependencyLimits::new(0, 0),
        options,
    )
}

/// Plan canonical authoring with privately resolved owner geometry.
pub fn plan_resolved_formula_archive<'nodes, 'text>(
    nodes: &'nodes [FormulaWriteNode<'text>],
    context: FormulaWriteContext,
    owners: &'nodes [ResolvedFormulaWriteOwner],
    dependency_limits: FormulaWriteDependencyLimits,
    options: DecodeOptions,
) -> Result<FormulaWritePlan<'nodes, 'text>, DecodeError> {
    plan_formula_archive_in(nodes, Some(context), owners, dependency_limits, options)
}

fn plan_formula_archive_in<'nodes, 'text>(
    nodes: &'nodes [FormulaWriteNode<'text>],
    context: Option<FormulaWriteContext>,
    owners: &'nodes [ResolvedFormulaWriteOwner],
    dependency_limits: FormulaWriteDependencyLimits,
    options: DecodeOptions,
) -> Result<FormulaWritePlan<'nodes, 'text>, DecodeError> {
    if options.recursion_limit == 0
        || options.recursion_limit > MAX_DEPTH
        || options.recursion_limit < 3
    {
        return Err(DecodeError::limited(DecodeLimit::Nesting {
            observed: 3,
            maximum: options.recursion_limit.min(MAX_DEPTH),
        }));
    }
    if options.max_fields < 1 {
        return Err(DecodeError::limited(DecodeLimit::Fields {
            observed: 1,
            maximum: options.max_fields,
        }));
    }
    if nodes.len() > options.max_nodes {
        return Err(DecodeError::limited(DecodeLimit::Nodes {
            observed: nodes.len(),
            maximum: options.max_nodes,
        }));
    }
    validate_owner_entries(owners.len(), options)?;
    let owner_work = owners
        .len()
        .checked_mul(owners.len())
        .ok_or_else(malformed)?;
    if owner_work > options.max_work {
        return Err(DecodeError::limited(DecodeLimit::Work {
            observed: owner_work,
            maximum: options.max_work,
        }));
    }
    validate_write_context(context, owners)?;
    let mut stack = 0usize;
    let mut thunks = ThunkStack::new();
    let mut ast_bytes = 0usize;
    let mut fields = 1usize;
    let mut text_bytes = 0usize;
    let mut plan_work_bytes = owner_work;
    let mut max_depth = 3u32;
    let maximum_output = options
        .max_bytes
        .min(usize::try_from(buffa::MAX_MESSAGE_BYTES).map_err(|_error| malformed())?);

    for node in nodes {
        if matches!(node, FormulaWriteNode::CellReference { .. }) && options.recursion_limit < 4 {
            return Err(DecodeError::limited(DecodeLimit::Nesting {
                observed: 4,
                maximum: options.recursion_limit,
            }));
        }
        plan_work_bytes = checked(plan_work_bytes, 8)?;
        if let FormulaWriteNode::Text(text) = node {
            text_bytes = checked(text_bytes, text.len())?;
            if text_bytes > options.max_text_bytes {
                return Err(DecodeError::limited(DecodeLimit::Text {
                    observed: text_bytes,
                    maximum: options.max_text_bytes,
                }));
            }
            plan_work_bytes = checked(plan_work_bytes, text.len())?;
        }
        if plan_work_bytes > options.max_work {
            return Err(DecodeError::limited(DecodeLimit::Work {
                observed: plan_work_bytes,
                maximum: options.max_work,
            }));
        }
        validate_write_node(node, &mut stack, &mut thunks, context, owners)?;
        let wire = wire_node_requirements(node, context, owners)?;
        ast_bytes = checked(ast_bytes, wire.ast_bytes)?;
        fields = checked(fields, wire.fields)?;
        max_depth = max_depth.max(wire.max_depth);
        if fields > options.max_fields {
            return Err(DecodeError::limited(DecodeLimit::Fields {
                observed: fields,
                maximum: options.max_fields,
            }));
        }
        let current_output = length_delimited_field_len(1, ast_bytes)?;
        if current_output > maximum_output {
            return Err(DecodeError::limited(DecodeLimit::Bytes {
                observed: current_output,
                maximum: maximum_output,
            }));
        }
    }
    if nodes.is_empty() || stack != 1 || thunks.depth != 0 || thunks.pending != 0 {
        return Err(DecodeError::invalid(InvalidReason::InvalidPostfix));
    }
    let mut output_bytes = length_delimited_field_len(1, ast_bytes)?;
    if contains_category(nodes) {
        output_bytes = checked(output_bytes, CATEGORY_TRANSLATION_FLAGS.len())?;
        fields = checked(fields, 6)?;
        if output_bytes > maximum_output {
            return Err(DecodeError::limited(DecodeLimit::Bytes {
                observed: output_bytes,
                maximum: maximum_output,
            }));
        }
        if fields > options.max_fields {
            return Err(DecodeError::limited(DecodeLimit::Fields {
                observed: fields,
                maximum: options.max_fields,
            }));
        }
    }
    let (precedent_count, range_count) = formula_dependency_counts(nodes, context, owners)?;
    let dependency_work = checked(nodes.len(), checked(precedent_count, range_count)?)?;
    if precedent_count > dependency_limits.max_precedents {
        return Err(DecodeError::limited(DecodeLimit::Nodes {
            observed: precedent_count,
            maximum: dependency_limits.max_precedents,
        }));
    }
    if range_count > dependency_limits.max_ranges {
        return Err(DecodeError::limited(DecodeLimit::Nodes {
            observed: range_count,
            maximum: dependency_limits.max_ranges,
        }));
    }
    // Encoding, strict raw readback, and hidden Buffa parity each make at
    // most one linear pass over the canonical bytes. The small per-node term
    // covers stack validation and exact-size arithmetic.
    let execute_work_bytes = output_bytes
        .checked_mul(3)
        .and_then(|work| nodes.len().checked_mul(8).and_then(|n| work.checked_add(n)))
        .ok_or_else(malformed)?;
    let work_bytes = checked(
        checked(plan_work_bytes, execute_work_bytes)?,
        dependency_work,
    )?;
    let requirements = FormulaWriteRequirements {
        output_bytes,
        ast_bytes,
        fields,
        work_bytes,
        nodes: nodes.len(),
        text_bytes,
        max_depth,
        allocations: 1,
        precedent_count,
        range_count,
    };
    validate_write_requirements(requirements, options)?;
    Ok(FormulaWritePlan {
        nodes,
        context,
        owners,
        requirements,
    })
}

/// Execute a validated canonical formula plan with one fallible exact reserve.
///
/// Production encoding is handwritten. Hidden Buffa lazy views cross-check
/// the completed borrowed bytes before they are returned.
pub fn execute_formula_archive_plan(
    plan: FormulaWritePlan<'_, '_>,
    options: DecodeOptions,
) -> Result<(Vec<u8>, FormulaWriteReport), DecodeError> {
    execute_formula_archive_plan_with_visitor(plan, options, &mut ())
}

/// Execute a plan and stream every preflighted owner-qualified dependency.
pub fn execute_formula_archive_plan_with_visitor(
    plan: FormulaWritePlan<'_, '_>,
    options: DecodeOptions,
    visitor: &mut dyn FormulaWriteDependencyVisitor,
) -> Result<(Vec<u8>, FormulaWriteReport), DecodeError> {
    validate_owner_entries(plan.owners.len(), options)?;
    validate_write_requirements(plan.requirements, options)?;
    let mut output = reserve_formula_output(plan.requirements.output_bytes)?;
    put_key(&mut output, 1, 2);
    put_varint(
        &mut output,
        u64::try_from(plan.requirements.ast_bytes).map_err(|_error| malformed())?,
    );
    for node in plan.nodes {
        let node_bytes = encoded_write_node_len_in(node, plan.context, plan.owners)?;
        put_key(&mut output, 1, 2);
        put_varint(
            &mut output,
            u64::try_from(node_bytes).map_err(|_error| malformed())?,
        );
        encode_write_node_in(&mut output, node, plan.context, plan.owners)?;
    }
    if contains_category(plan.nodes) {
        output.extend_from_slice(&CATEGORY_TRANSLATION_FLAGS);
    }
    if output.len() != plan.requirements.output_bytes {
        return Err(malformed());
    }
    validate_canonical_formula_output(&output, plan.nodes, plan.context, plan.owners, options)?;
    emit_formula_dependencies(plan.nodes, plan.context, plan.owners, visitor)?;
    Ok((
        output,
        FormulaWriteReport {
            requirements: plan.requirements,
        },
    ))
}

/// Convenience wrapper around [`plan_formula_archive`] and
/// [`execute_formula_archive_plan`].
pub fn encode_formula_archive(
    nodes: &[FormulaWriteNode<'_>],
    options: DecodeOptions,
) -> Result<(Vec<u8>, FormulaWriteReport), DecodeError> {
    execute_formula_archive_plan(plan_formula_archive(nodes, options)?, options)
}
