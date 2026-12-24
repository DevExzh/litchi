use super::*;

#[test]
fn literal_if_checks_the_complete_envelope_and_bounds() {
    let reference = node(36, |out| {
        bytes(out, 26, &[8, 2, 16, 1]);
        bytes(out, 27, &[8, 5, 16, 0]);
    });
    let nodes = vec![
        reference,
        node(34, |_| {}),
        node(19, |out| bytes(out, 6, "✓😀".as_bytes())),
        node(35, |_| {}),
        node(34, |_| {}),
        node(19, |out| bytes(out, 6, b"")),
        node(35, |_| {}),
        node(16, |out| {
            varint(out, 2, 62);
            varint(out, 3, 3);
        }),
    ];
    let body = formula(&nodes);
    assert!(may_end_in_literal_if(&body));
    assert!(!may_end_in_literal_if(&body[..body.len() - 1]));
    let (found, usage) = inspect_literal_if(&body, context(), options(&body)).unwrap();
    let found = found.unwrap();
    assert_eq!(found.condition, CellCoordinate { row: 1, column: 1 });
    assert_eq!(
        (found.if_true, found.if_false),
        (BranchLiteral::Text("✓😀"), BranchLiteral::Text(""))
    );
    assert_eq!(usage.node_count(), 8);
    assert_eq!(usage.precedent_count(), 1);
    assert_eq!(usage.text_bytes(), 7);
    assert_eq!(usage.allocations(), 0);
    let probe = |data: &[u8]| {
        inspect_literal_if(data, context(), options(data))
            .unwrap()
            .0
            .is_some()
    };
    let number = |value: f64, delta: u64| {
        node(17, |out| {
            out.push(0x21);
            out.extend_from_slice(&value.to_le_bytes());
            let (low, high) = formula_decimal128_parts(value).unwrap();
            varint(out, 42, low + delta);
            varint(out, 43, high);
        })
    };
    let mut typed = nodes.clone();
    typed[2] = number(7.0, 0);
    typed[5] = number(9.0, 0);
    let numeric = formula(&typed);
    let result = inspect_literal_if(&numeric, context(), options(&numeric))
        .unwrap()
        .0
        .unwrap();
    assert_eq!(
        (result.if_true, result.if_false),
        (BranchLiteral::Number(7.0), BranchLiteral::Number(9.0))
    );
    typed[2] = number(7.0, 1);
    assert!(!probe(&formula(&typed)));
    typed[2] = node(18, |out| varint(out, 5, 1));
    typed[5] = node(18, |out| varint(out, 5, 0));
    let binary = formula(&typed);
    let result = inspect_literal_if(&binary, context(), options(&binary))
        .unwrap()
        .0
        .unwrap();
    assert_eq!(
        (result.if_true, result.if_false),
        (BranchLiteral::Boolean(true), BranchLiteral::Boolean(false))
    );
    typed[5] = node(18, |out| varint(out, 5, 2));
    assert!(!probe(&formula(&typed)));
    for end in 0..body.len() {
        assert!(!probe(&body[..end]));
    }
    let mut extended = body.clone();
    varint(&mut extended, 2, 5);
    assert!(!probe(&extended));
    for index in 0..nodes.len() {
        let mut extra = nodes.clone();
        varint(&mut extra[index], 25, 1);
        assert!(!probe(&formula(&extra)));
    }
    for (at, other) in [
        (
            0,
            node(36, |out| {
                bytes(out, 26, &[8, 2]);
                bytes(out, 27, &[8, 15]);
            }),
        ),
        (1, node(35, |_| {})),
        (2, node(19, |out| bytes(out, 6, &[255]))),
        (5, node(18, |out| varint(out, 5, 1))),
        (
            7,
            node(16, |out| {
                varint(out, 2, 62);
                varint(out, 3, 2);
            }),
        ),
        (
            7,
            node(16, |out| {
                varint(out, 2, 168);
                varint(out, 3, 3);
            }),
        ),
    ] {
        let mut changed = nodes.clone();
        changed[at] = other;
        assert!(!probe(&formula(&changed)));
    }
    let mut short = options(&body);
    short.max_nodes = 7;
    assert!(inspect_literal_if(&body, context(), short).is_err());
    let mut short = options(&body);
    short.max_text_bytes = 6;
    assert!(inspect_literal_if(&body, context(), short).is_err());
}

#[test]
fn supported_postfix_nodes_and_owner_aware_precedents_stream_in_order() {
    let number = node(17, |node| fixed64(node, 4, 3.5f64.to_bits()));
    let local = node(27, |node| {
        let mut reference = Vec::new();
        varint(&mut reference, 1, 2);
        varint(&mut reference, 2, 3);
        varint(&mut reference, 3, 1);
        varint(&mut reference, 4, 0);
        bytes(node, 15, &reference);
    });
    let relative = node(36, |node| {
        let mut row = Vec::new();
        varint(&mut row, 1, u64::from(zigzag(-1)));
        let mut column = Vec::new();
        varint(&mut column, 1, u64::from(zigzag(2)));
        bytes(node, 26, &column);
        bytes(node, 27, &row);
    });
    let add = node(1, |_| {});
    let function = node(16, |node| {
        varint(node, 2, 168);
        varint(node, 3, 2);
    });
    let source = formula(&[number, local, relative, add, function]);
    let mut facts = Facts::default();
    let report =
        decode_formula_archive_with_visitor(&source, context(), options(&source), &mut facts)
            .unwrap();
    assert_eq!(report.node_count(), 5);
    assert_eq!(report.precedent_count(), 2);
    assert_eq!(report.allocations(), 0);
    assert_eq!(
        facts.nodes[0],
        FormulaNode::Number {
            bits: 3.5f64.to_bits()
        }
    );
    assert_eq!(
        facts.precedents,
        vec![
            LocalPrecedent {
                owner: 7,
                coordinate: CellCoordinate { row: 2, column: 3 },
                uid: None,
            },
            LocalPrecedent {
                owner: 7,
                coordinate: CellCoordinate { row: 3, column: 7 },
                uid: None,
            }
        ]
    );
    assert_eq!(
        facts.nodes.last(),
        Some(&FormulaNode::Function {
            identifier: 168,
            argument_count: 2
        })
    );
}

#[test]
fn raw_local_range_streams_each_precedent_once() {
    let nodes = [FormulaWriteNode::ResolvedRange {
        owner: None,
        start: FormulaWriteCellReference::new(1, 2, false, false),
        end: FormulaWriteCellReference::new(2, 3, false, false),
    }];
    let write_options = options(&[0; 4_096]);
    let plan = plan_resolved_formula_archive(
        &nodes,
        FormulaWriteContext::new(7, 4, 5, 20, 20),
        &[],
        FormulaWriteDependencyLimits::new(100, 1),
        write_options,
    )
    .expect("local range writer plan");
    let (source, _) = execute_formula_archive_plan(plan, write_options).expect("local range bytes");

    let mut facts = Facts::default();
    let report =
        decode_formula_archive_with_visitor(&source, context(), options(&source), &mut facts)
            .expect("raw local range decode");
    assert_eq!(report.node_count(), 1);
    assert_eq!(report.range_count(), 1);
    assert_eq!(report.precedent_count(), 4);
    assert_eq!(facts.precedents.len(), 4);
}

#[test]
fn raw_colon_tract_accepts_proto2_default_and_matches_native_oracle() {
    use buffa::Message as _;

    let source = local_colon_tract(false, false, false, false);
    let oracle = litchi_iwa_protos::tsce::FormulaArchive::decode_from_slice(source.as_slice())
        .expect("native colon tract should decode through Buffa oracle");
    assert_eq!(oracle.ast_node_array.ast_node.len(), 1);
    assert_eq!(
        oracle.ast_node_array.ast_node[0].ast_node_type(),
        litchi_iwa_protos::tsce::ast_node_array_archive::AstNodeType::ColonTractNode
    );

    let mut facts = Facts::default();
    let report =
        decode_formula_archive_with_visitor(&source, context(), options(&source), &mut facts)
            .expect("strict raw colon tract should accept omitted default");
    assert_eq!(report.node_count(), 1);
    assert_eq!(report.range_count(), 1);
    assert_eq!(report.precedent_count(), 4);
    assert_eq!(
        facts.nodes,
        vec![FormulaNode::LocalRange {
            top: 1,
            left: 2,
            bottom: 2,
            right: 3,
            begin_row_is_sticky: false,
            begin_column_is_sticky: false,
            end_row_is_sticky: false,
            end_column_is_sticky: false,
            whole_rows: false,
            whole_columns: false,
        }]
    );
}

#[test]
fn raw_colon_tract_rejects_malformed_repeated_and_false_default_forms() {
    for source in [
        local_colon_tract(false, false, false, true),
        local_colon_tract(false, false, true, false),
    ] {
        let error =
            decode_formula_archive_with_visitor(&source, context(), options(&source), &mut ())
                .expect_err("malformed colon tract should fail closed");
        assert!(error.invalid_reason().is_some());
    }

    // An explicit false is not equivalent to the proto2 default and must
    // remain rejected by both the handwritten reader and the Buffa oracle.
    let mut sticky = Vec::new();
    for field in 1..=4 {
        varint(&mut sticky, field, 0);
    }
    let mut colon = Vec::new();
    bytes(&mut colon, 1, &relative_range(-3, Some(-2)));
    bytes(&mut colon, 2, &relative_range(-3, Some(-2)));
    varint(&mut colon, 5, 0);
    let source = formula(&[node(67, |node| {
        bytes(node, 33, &sticky);
        bytes(node, 40, &colon);
    })]);
    assert!(
        decode_formula_archive_with_visitor(&source, context(), options(&source), &mut ()).is_err()
    );
}

#[test]
fn raw_colon_tract_unknown_is_opaque_only_when_opted_in_and_work_is_bounded() {
    let source = local_colon_tract(false, true, false, false);
    assert!(
        decode_formula_archive_with_visitor(&source, context(), options(&source), &mut ()).is_err()
    );
    let report = decode_formula_archive_with_visitor(
        &source,
        context(),
        options(&source).with_opaque_unknown_fields(true),
        &mut (),
    )
    .expect("opaque nested extension should remain bounded");
    assert_eq!(report.node_count(), 1);
    let probe = inspect_formula_archive(
        &source,
        context(),
        options(&source).with_opaque_unknown_fields(true),
    )
    .expect("opaque nested extension should inspect");
    let one_below = DecodeOptions::new(
        source.len(),
        2_000_000,
        probe.work().saturating_sub(1),
        16,
        100_000,
        1_000_000,
    )
    .with_opaque_unknown_fields(true);
    assert!(matches!(
        inspect_formula_archive(&source, context(), one_below)
            .unwrap_err()
            .resource_limit(),
        Some(DecodeLimit::Work { .. })
    ));
}

#[test]
fn malformed_duplicate_unknown_and_external_forms_fail_closed() {
    let mut duplicate = node(17, |node| fixed64(node, 4, 1.0f64.to_bits()));
    varint(&mut duplicate, 1, 17);
    let duplicate = formula(&[duplicate]);
    assert_eq!(
        reason(
            decode_formula_archive_with_visitor(
                &duplicate,
                context(),
                options(&duplicate),
                &mut ()
            )
            .unwrap_err()
        ),
        InvalidReason::DuplicateField
    );

    let mut unknown = node(17, |node| fixed64(node, 4, 1.0f64.to_bits()));
    varint(&mut unknown, 48, 1);
    let unknown = formula(&[unknown]);
    assert_eq!(
        reason(
            decode_formula_archive_with_visitor(&unknown, context(), options(&unknown), &mut ())
                .unwrap_err()
        ),
        InvalidReason::UnexpectedField
    );

    let wrong_wire = formula(&[node(19, |node| varint(node, 6, 1))]);
    assert_eq!(
        reason(
            decode_formula_archive_with_visitor(
                &wrong_wire,
                context(),
                options(&wrong_wire),
                &mut ()
            )
            .unwrap_err()
        ),
        InvalidReason::MalformedWire
    );

    let noncanonical = [0x0a, 0x02, 0x0a, 0x80];
    assert_eq!(
        reason(
            decode_formula_archive_with_visitor(
                &noncanonical,
                context(),
                options(&noncanonical),
                &mut ()
            )
            .unwrap_err()
        ),
        InvalidReason::MalformedWire
    );

    let cross = formula(&[node(28, |_| {})]);
    assert_eq!(
        reason(
            decode_formula_archive_with_visitor(&cross, context(), options(&cross), &mut ())
                .unwrap_err()
        ),
        InvalidReason::ExternalOwner
    );
    let unsupported = formula(&[node(19, |_| {})]);
    assert_eq!(
        reason(
            decode_formula_archive_with_visitor(
                &unsupported,
                context(),
                options(&unsupported),
                &mut ()
            )
            .unwrap_err()
        ),
        InvalidReason::UnsupportedFormula
    );
}

#[test]
fn scalar_admission_predicate_excludes_native_only_shapes() {
    for node_type in 1..=18 {
        assert!(is_scalar_visitor_node_type(node_type));
    }
    for node_type in [22, 23, 27, 29, 32, 33, 45] {
        assert!(is_scalar_visitor_node_type(node_type));
    }
    for node_type in [
        19_u32, // string
        20,     // date
        21,     // duration
        24,     // array
        25,     // list
        26,     // thunk
        28,     // cross-table cell reference
        31,     // unknown function
        36,     // coordinate-based cell reference
        67,     // colon tract / cross-axis range
    ] {
        assert!(!is_scalar_visitor_node_type(node_type));
    }
}

#[test]
fn opaque_unknown_fields_accept_noncanonical_value_varints_only_when_opted_in() {
    let number = node(17, |node| fixed64(node, 4, 1.0f64.to_bits()));
    let mut source = formula(&[number]);
    // Field 48 has a canonical key, but its zero value is intentionally
    // overlong.  The compatibility path must preserve this opaque value;
    // known scalar accessors remain canonical-only.
    source.extend_from_slice(&[0x80, 0x03, 0x80, 0x00]);

    assert_eq!(
        reason(
            decode_formula_archive_with_visitor(&source, context(), options(&source), &mut ())
                .unwrap_err()
        ),
        InvalidReason::UnexpectedField
    );
    let report = decode_formula_archive_with_visitor(
        &source,
        context(),
        options(&source).with_opaque_unknown_fields(true),
        &mut (),
    )
    .expect("opted-in opaque unknown field");
    assert_eq!(report.node_count(), 1);
}

#[test]
fn opaque_mode_does_not_hide_schema_known_unmodeled_node_fields() {
    let source = formula(&[node(17, |node| {
        fixed64(node, 4, 1.0f64.to_bits());
        // ASTNode field 8 is the schema-known duration payload, not an
        // extension field.  A number carrying it must not be rendered as
        // a plain scalar merely because opaque mode is enabled.
        fixed64(node, 8, 2.0f64.to_bits());
    })]);

    for options in [
        options(&source),
        options(&source).with_opaque_unknown_fields(true),
    ] {
        assert_eq!(
            reason(
                decode_formula_archive_with_visitor(&source, context(), options, &mut ())
                    .unwrap_err()
            ),
            InvalidReason::UnsupportedFormula
        );
    }
}

#[test]
fn opaque_unknown_fields_are_allowed_in_nested_validation_envelopes() {
    let mut sticky = Vec::new();
    for field in 1..=4 {
        varint(&mut sticky, field, 0);
    }
    varint(&mut sticky, 6, 1);
    let strict = options(&sticky);
    let mut strict_budget = Budget::new(&sticky, strict).unwrap();
    assert!(validate_sticky(&sticky, [false; 4], &mut strict_budget, strict,).is_err());
    let opaque = strict.with_opaque_unknown_fields(true);
    let mut opaque_budget = Budget::new(&sticky, opaque).unwrap();
    validate_sticky(&sticky, [false; 4], &mut opaque_budget, opaque).unwrap();

    let uid = FormulaWriteOwnerUid::from_halves(0x0000_0002_0000_0001, 0x0000_0004_0000_0003);
    let words = [1_u32, 2, 3, 4];
    let mut uuid = Vec::new();
    for (field, word) in (2..=5).zip(words) {
        varint(&mut uuid, field, u64::from(word));
    }
    varint(&mut uuid, 6, 1);
    let mut extra = Vec::new();
    bytes(&mut extra, 1, &uuid);
    varint(&mut extra, 2, 1);
    let strict = options(&extra);
    let mut strict_budget = Budget::new(&extra, strict).unwrap();
    assert!(validate_cross_extra(Some(&extra), Some(uid), &mut strict_budget, strict,).is_err());
    let opaque = strict.with_opaque_unknown_fields(true);
    let mut opaque_budget = Budget::new(&extra, opaque).unwrap();
    validate_cross_extra(Some(&extra), Some(uid), &mut opaque_budget, opaque).unwrap();
    let mut opaque_budget = Budget::new(&extra, opaque).unwrap();
    assert_eq!(
        decode_cross_uid(&extra, &mut opaque_budget, opaque).unwrap(),
        uid
    );
}
