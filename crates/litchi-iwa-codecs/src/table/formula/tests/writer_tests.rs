use super::*;

#[test]
fn writer_encodes_each_lazy_argument_as_an_isolated_expression() {
    use FormulaWriteNode as N;

    let options = broad_write_options();
    let call = |identifier, argument_count| N::Function {
        identifier,
        argument_count,
    };
    let nodes = [
        N::CellReference {
            column: FormulaWriteAxis::new(-1, false),
            row: FormulaWriteAxis::new(0, false),
        },
        N::BeginThunk,
        N::Text("ready"),
        N::EndThunk,
        N::BeginThunk,
        N::Text("wait"),
        N::EndThunk,
        call(62, 3),
    ];
    let plan = plan_formula_archive(&nodes, options).unwrap();
    assert_eq!(plan.requirements().nodes(), 8);
    let (actual, _) = execute_formula_archive_plan(plan, options).unwrap();
    assert_eq!(
        actual,
        formula(&[
            node(36, |out| {
                bytes(out, 26, &[8, 1, 16, 0]);
                bytes(out, 27, &[8, 0, 16, 0]);
            }),
            node(34, |_| {}),
            node(19, |out| bytes(out, 6, b"ready")),
            node(35, |_| {}),
            node(34, |_| {}),
            node(19, |out| bytes(out, 6, b"wait")),
            node(35, |_| {}),
            node(16, |out| {
                varint(out, 2, 62);
                varint(out, 3, 3);
            }),
        ])
    );
    let flag = N::Boolean(true);
    let open = N::BeginThunk;
    let close = N::EndThunk;
    let two = call(62, 2);
    let binary = N::Binary(BinaryOperator::Add);
    for invalid in [
        vec![open, flag, close],
        vec![flag, close],
        vec![flag, open, flag, two],
        vec![flag, open, close, two],
        vec![flag, open, flag, binary, flag, close, two],
        vec![flag, open, flag, flag, close, call(62, 3)],
        vec![flag, open, flag, close, flag, call(62, 3)],
        vec![flag, open, flag, close, call(235, 2)],
        vec![flag, open, flag, close, open, flag, close, call(313, 3)],
        vec![
            flag,
            open,
            flag,
            close,
            open,
            flag,
            close,
            open,
            flag,
            close,
            call(62, 4),
        ],
    ] {
        assert!(
            plan_formula_archive(&invalid, options).is_err(),
            "{invalid:?}"
        );
    }
    let mut nested = Vec::new();
    for _ in 0..64 {
        nested.extend([flag, open]);
    }
    nested.push(flag);
    for _ in 0..64 {
        nested.extend([close, two]);
    }
    let plan = plan_formula_archive(&nested, options).unwrap();
    execute_formula_archive_plan(plan, options).unwrap();
    nested.splice(..0, [flag, open]);
    nested.extend([close, two]);
    assert!(matches!(
        plan_formula_archive(&nested, options)
            .unwrap_err()
            .resource_limit(),
        Some(DecodeLimit::Nesting {
            observed: 65,
            maximum: 64
        })
    ));
}

#[test]
fn writer_canonicalizes_every_frozen_node_and_matches_strict_and_buffa_views() {
    let nodes = [
        FormulaWriteNode::Number(2.0),
        FormulaWriteNode::Text("x"),
        FormulaWriteNode::Binary(BinaryOperator::Concatenate),
        FormulaWriteNode::Boolean(true),
        FormulaWriteNode::Percent,
        FormulaWriteNode::CellReference {
            column: FormulaWriteAxis::new(-2, false),
            row: FormulaWriteAxis::new(3, true),
        },
        FormulaWriteNode::Range,
        FormulaWriteNode::Function {
            identifier: 168,
            argument_count: 1,
        },
        FormulaWriteNode::Binary(BinaryOperator::Add),
        FormulaWriteNode::Negation,
    ];
    let options = broad_write_options();
    let plan = plan_formula_archive(&nodes, options).unwrap();
    let requirements = plan.requirements();
    let (output, report) = execute_formula_archive_plan(plan, options).unwrap();
    assert_eq!(output.len(), requirements.output_bytes());
    assert_eq!(output.capacity(), requirements.output_bytes());
    assert_eq!(requirements.allocations(), 1);
    assert_eq!(report.requirements(), requirements);

    let root: projection::FormulaArchiveLazyView<'_> =
        options.buffa().decode_lazy_view(output.as_slice()).unwrap();
    assert!(root.has_ast_node_array());
    assert!(root.host_column.is_none());
    let mut budget = Budget::new(&output, options).unwrap();
    let mut ast = root.ast_node_array;
    for expected in &nodes {
        let node = next_field(&mut ast, &mut budget, 2)
            .unwrap()
            .unwrap()
            .bytes()
            .unwrap();
        validate_canonical_write_node(node, expected, None, &[], &mut budget, options).unwrap();
    }
    assert!(ast.is_empty());
}

/// A category reference is written exactly as the native encoder
/// writes it, streams its two group-by-owner precedents, and reads back as
/// an opaque, non-evaluable dependency operand.
#[test]
fn writer_category_reference_matches_native_host_shape() {
    use buffa::Message as _;
    use litchi_iwa_protos::{tsce, tsp};

    let uuid = |lower: u64, upper: u64| tsp::Uuid { lower, upper };
    let category = FormulaWriteCategoryReference::new(
        FormulaWriteOwnerUid::from_halves(5, 9),
        FormulaWriteOwnerUid::from_halves(11, 1),
        FormulaWriteOwnerUid::from_halves(0x8000_0000_0000_0001, 0),
        1,
        -1,
        13,
        (9, 1),
        (1, 4),
    );
    let nodes = [
        FormulaWriteNode::CategoryReference(category),
        FormulaWriteNode::Number(2.0),
        FormulaWriteNode::Binary(BinaryOperator::Divide),
    ];
    let (context, owners) = resolved_context();
    let options = broad_write_options();
    let plan = plan_resolved_formula_archive(
        &nodes,
        context,
        &owners,
        FormulaWriteDependencyLimits::new(2, 0),
        options,
    )
    .unwrap();
    assert_eq!(plan.requirements().precedent_count(), 2);
    struct Precedents(Vec<(u32, u32, u32)>);
    impl FormulaWriteDependencyVisitor for Precedents {
        fn visit_precedent(&mut self, precedent: FormulaWritePrecedent) -> Result<(), DecodeError> {
            self.0
                .push((precedent.internal_owner, precedent.row, precedent.column));
            Ok(())
        }
    }
    let mut precedents = Precedents(Vec::new());
    let (output, _) =
        execute_formula_archive_plan_with_visitor(plan, options, &mut precedents).unwrap();
    assert_eq!(precedents.0, [(13, 9, 1), (13, 1, 4)]);

    let oracle = tsce::FormulaArchive::decode_from_slice(output.as_slice()).unwrap();
    let mut host = oracle.clone();
    host.ast_node_array.ast_node[0] = tsce::ast_node_array_archive::AstNodeArchive {
        ast_node_type: tsce::ast_node_array_archive::AstNodeType::CategoryRefNode as i32,
        ast_category_ref: Some(tsce::ast_node_array_archive::AstCategoryReferenceArchive {
            category_ref: tsce::CategoryReferenceArchive {
                group_by_uid: uuid(5, 9),
                column_uid: uuid(11, 1),
                aggregate_type: 1,
                group_level: -1,
                preserve_flags: Some(tsce::PreserveColumnRowFlagsArchive {
                    begin_row_is_absolute: false,
                    begin_column_is_absolute: true,
                    end_row_is_absolute: Some(false),
                    end_column_is_absolute: Some(false),
                }),
                absolute_group_uid: Some(uuid(0x8000_0000_0000_0001, 0)),
                agg_index_level: Some(u32::from(u16::MAX)),
                ..Default::default()
            },
        }),
        ..Default::default()
    };
    host.translation_flags = Some(tsce::FormulaTranslationFlagsArchive {
        excel_import_translation: Some(false),
        number_to_date_coercion_removal_translation: Some(false),
        contains_uid_form_references: Some(false),
        contains_frozen_references: Some(false),
        returns_percent_formatted: Some(true),
    });
    assert_eq!(output, host.encode_to_vec());

    let registry = read_registry(&[
        ResolvedFormulaWriteOwner::new(
            FormulaWriteOwnerUid::from_halves(1, 1),
            context.internal_owner,
            context.rows,
            context.columns,
        ),
        owners[0],
    ]);
    let mut facts = ResolvedReadFacts::default();
    let report = inspect_resolved_formula_dependencies_with_visitor(
        &output, context, &registry, options, &mut facts,
    )
    .unwrap();
    assert!(!report.evaluator_supported());
    assert!(facts.precedents.is_empty());
    assert!(
        decode_resolved_formula_archive_with_visitor(
            &output,
            context,
            &registry,
            options,
            &mut ResolvedReadFacts::default(),
        )
        .is_err()
    );
}

#[test]
fn writer_rejects_noncanonical_scalars_and_malformed_postfix() {
    let options = broad_write_options();
    for nodes in [
        vec![FormulaWriteNode::Number(f64::NAN)],
        vec![FormulaWriteNode::Number(f64::INFINITY)],
        vec![FormulaWriteNode::Text("bad\0text")],
        vec![FormulaWriteNode::Binary(BinaryOperator::Add)],
        vec![FormulaWriteNode::Number(1.0), FormulaWriteNode::Number(2.0)],
        vec![FormulaWriteNode::Function {
            identifier: 0,
            argument_count: 0,
        }],
    ] {
        assert!(plan_formula_archive(&nodes, options).is_err());
    }
}

#[test]
fn writer_number_and_every_binary_operator_have_frozen_canonical_tags() {
    let options = broad_write_options();
    let (number, _) = encode_formula_archive(&[FormulaWriteNode::Number(2.0)], options).unwrap();
    assert_eq!(
        number,
        [
            0x0a, 0x1b, 0x0a, 0x19, 0x08, 0x11, 0x21, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00,
            0x40, 0xd0, 0x02, 0x02, 0xd8, 0x02, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0xa0,
            0x30,
        ]
    );

    for (operator, kind) in [
        (BinaryOperator::Add, 1),
        (BinaryOperator::Subtract, 2),
        (BinaryOperator::Multiply, 3),
        (BinaryOperator::Divide, 4),
        (BinaryOperator::Power, 5),
        (BinaryOperator::Concatenate, 6),
        (BinaryOperator::GreaterThan, 7),
        (BinaryOperator::GreaterThanOrEqual, 8),
        (BinaryOperator::LessThan, 9),
        (BinaryOperator::LessThanOrEqual, 10),
        (BinaryOperator::Equal, 11),
        (BinaryOperator::NotEqual, 12),
    ] {
        let nodes = [
            FormulaWriteNode::Number(1.0),
            FormulaWriteNode::Number(2.0),
            FormulaWriteNode::Binary(operator),
        ];
        let (output, _) = encode_formula_archive(&nodes, options).unwrap();
        let root: projection::FormulaArchiveLazyView<'_> =
            options.buffa().decode_lazy_view(&output).unwrap();
        let mut ast = root.ast_node_array;
        let mut budget = Budget::new(&output, options).unwrap();
        let _left = next_field(&mut ast, &mut budget, 2).unwrap().unwrap();
        let _right = next_field(&mut ast, &mut budget, 2).unwrap().unwrap();
        let binary = next_field(&mut ast, &mut budget, 2)
            .unwrap()
            .unwrap()
            .bytes()
            .unwrap();
        let view: projection::ASTNodeArchiveLazyView<'_> =
            options.buffa().decode_lazy_view(binary).unwrap();
        assert_eq!(u32::try_from(view.node_type).unwrap(), kind);
        assert!(ast.is_empty());
    }
}

#[test]
fn writer_preserves_direct_negative_zero_and_matching_decimal128_sign() {
    let options = broad_write_options();
    let (output, _) = encode_formula_archive(&[FormulaWriteNode::Number(-0.0)], options).unwrap();
    let root: projection::FormulaArchiveLazyView<'_> =
        options.buffa().decode_lazy_view(&output).unwrap();
    let mut ast = root.ast_node_array;
    let mut budget = Budget::new(&output, options).unwrap();
    let node = next_field(&mut ast, &mut budget, 2)
        .unwrap()
        .unwrap()
        .bytes()
        .unwrap();
    let view: projection::ASTNodeArchiveLazyView<'_> =
        options.buffa().decode_lazy_view(node).unwrap();
    assert_eq!(view.number.unwrap().to_bits(), (-0.0f64).to_bits());
    assert_eq!(view.decimal_low, Some(0));
    assert_eq!(view.decimal_high, Some(0xb040_0000_0000_0000));
    assert!(ast.is_empty());

    assert_eq!(
        formula_decimal128_parts(0.75).unwrap(),
        (75, 0x303c_0000_0000_0000)
    );
    assert_eq!(
        formula_decimal128_parts(1e-5).unwrap(),
        (1, 0x3036_0000_0000_0000)
    );
}

#[test]
fn writer_exact_requirements_are_inclusive_and_each_max_minus_one_refuses() {
    let nodes = [
        FormulaWriteNode::Text("bounded"),
        FormulaWriteNode::CellReference {
            column: FormulaWriteAxis::new(1, false),
            row: FormulaWriteAxis::new(2, true),
        },
        FormulaWriteNode::Binary(BinaryOperator::Add),
    ];
    let broad = broad_write_options();
    let requirements = plan_formula_archive(&nodes, broad).unwrap().requirements();
    let exact = write_options(
        requirements.output_bytes(),
        requirements.fields(),
        requirements.work_bytes(),
        requirements.nodes(),
        requirements.text_bytes(),
        requirements.max_depth(),
    );
    let plan = plan_formula_archive(&nodes, exact).unwrap();
    let (output, report) = execute_formula_archive_plan(plan, exact).unwrap();
    assert_eq!(output.capacity(), output.len());
    assert_eq!(report.requirements().allocations(), 1);

    let limited = [
        write_options(
            requirements.output_bytes() - 1,
            requirements.fields(),
            requirements.work_bytes(),
            requirements.nodes(),
            requirements.text_bytes(),
            requirements.max_depth(),
        ),
        write_options(
            requirements.output_bytes(),
            requirements.fields() - 1,
            requirements.work_bytes(),
            requirements.nodes(),
            requirements.text_bytes(),
            requirements.max_depth(),
        ),
        write_options(
            requirements.output_bytes(),
            requirements.fields(),
            requirements.work_bytes() - 1,
            requirements.nodes(),
            requirements.text_bytes(),
            requirements.max_depth(),
        ),
        write_options(
            requirements.output_bytes(),
            requirements.fields(),
            requirements.work_bytes(),
            requirements.nodes() - 1,
            requirements.text_bytes(),
            requirements.max_depth(),
        ),
        write_options(
            requirements.output_bytes(),
            requirements.fields(),
            requirements.work_bytes(),
            requirements.nodes(),
            requirements.text_bytes() - 1,
            requirements.max_depth(),
        ),
        write_options(
            requirements.output_bytes(),
            requirements.fields(),
            requirements.work_bytes(),
            requirements.nodes(),
            requirements.text_bytes(),
            requirements.max_depth() - 1,
        ),
    ];
    for limited in limited {
        let error = plan_formula_archive(&nodes, limited).unwrap_err();
        assert!(error.resource_limit().is_some());
    }
}

#[test]
fn writer_execute_rechecks_lowered_ceiling_before_reserving_output() {
    let nodes = [FormulaWriteNode::Number(1.0)];
    let broad = broad_write_options();
    let plan = plan_formula_archive(&nodes, broad).unwrap();
    let requirements = plan.requirements();
    let lowered = write_options(
        requirements.output_bytes() - 1,
        requirements.fields(),
        requirements.work_bytes(),
        requirements.nodes(),
        requirements.text_bytes(),
        requirements.max_depth(),
    );
    assert!(matches!(
        execute_formula_archive_plan(plan, lowered)
            .unwrap_err()
            .resource_limit(),
        Some(DecodeLimit::Bytes { .. })
    ));
}

#[test]
fn writer_allocation_failure_is_typed_and_content_free() {
    assert!(matches!(
        reserve_formula_output(usize::MAX)
            .unwrap_err()
            .resource_limit(),
        Some(DecodeLimit::Allocation {
            requested: usize::MAX
        })
    ));
}

#[test]
fn writer_preempts_node_text_work_field_and_byte_limits_during_planning() {
    let many = vec![FormulaWriteNode::Number(1.0); 8_192];
    assert!(matches!(
        plan_formula_archive(
            &many,
            write_options(usize::MAX, usize::MAX, usize::MAX, 1, usize::MAX, 16)
        )
        .unwrap_err()
        .resource_limit(),
        Some(DecodeLimit::Nodes {
            observed: 8192,
            maximum: 1
        })
    ));

    let text = [FormulaWriteNode::Text("later\0")];
    assert!(matches!(
        plan_formula_archive(
            &text,
            write_options(usize::MAX, usize::MAX, usize::MAX, 1, 1, 16)
        )
        .unwrap_err()
        .resource_limit(),
        Some(DecodeLimit::Text { .. })
    ));
    assert!(matches!(
        plan_formula_archive(
            &text,
            write_options(usize::MAX, usize::MAX, 7, 1, usize::MAX, 16)
        )
        .unwrap_err()
        .resource_limit(),
        Some(DecodeLimit::Work { .. })
    ));

    let nodes = [FormulaWriteNode::Number(1.0), FormulaWriteNode::Negation];
    assert!(matches!(
        plan_formula_archive(&nodes, write_options(usize::MAX, 2, usize::MAX, 2, 0, 16))
            .unwrap_err()
            .resource_limit(),
        Some(DecodeLimit::Fields { .. })
    ));
    assert!(matches!(
        plan_formula_archive(&nodes, write_options(3, usize::MAX, usize::MAX, 2, 0, 16))
            .unwrap_err()
            .resource_limit(),
        Some(DecodeLimit::Bytes { .. })
    ));
}

#[test]
fn writer_four_thousand_to_eight_thousand_nodes_is_strictly_linear() {
    fn requirements(count: usize) -> FormulaWriteRequirements {
        let mut nodes = Vec::with_capacity(count);
        nodes.push(FormulaWriteNode::Number(1.0));
        for _ in 1..count {
            nodes.push(FormulaWriteNode::Negation);
        }
        plan_formula_archive(&nodes, broad_write_options())
            .unwrap()
            .requirements()
    }
    let four = requirements(4_096);
    let eight = requirements(8_192);
    assert_eq!(eight.nodes(), four.nodes() * 2);
    assert!(eight.output_bytes() <= four.output_bytes() * 2);
    assert!(eight.ast_bytes() <= four.ast_bytes() * 2);
    assert!(eight.fields() <= four.fields() * 2);
    assert!(eight.work_bytes() <= four.work_bytes() * 2);
    assert_eq!(four.allocations(), 1);
    assert_eq!(eight.allocations(), 1);
}
