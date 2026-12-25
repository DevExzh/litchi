use super::*;

#[test]
fn unsupported_local_unreachable_is_dependency_visible_but_impacted_evaluation_refuses() {
    let string = node(19, |node| bytes(node, 6, b"preserve"));
    let local = node(27, |node| {
        let mut reference = Vec::new();
        varint(&mut reference, 1, 2);
        varint(&mut reference, 2, 3);
        varint(&mut reference, 3, 0);
        varint(&mut reference, 4, 0);
        bytes(node, 15, &reference);
    });
    let unknown_function = node(16, |node| {
        varint(node, 2, 999);
        varint(node, 3, 1);
    });
    let source = formula(&[string, local, unknown_function]);
    let mut facts = DependencyFacts::default();
    let report =
        inspect_formula_dependencies_with_visitor(&source, context(), options(&source), &mut facts)
            .unwrap();
    assert_eq!(report.node_count(), 3);
    assert_eq!(report.precedent_count(), 1);
    assert_eq!(report.unsupported_local_count(), 2);
    assert_eq!(facts.precedents[0].owner(), 7);
    assert_eq!(
        facts.unsupported,
        vec![
            UnsupportedLocal {
                node_type: 19,
                function_identifier: None
            },
            UnsupportedLocal {
                node_type: 16,
                function_identifier: Some(999)
            }
        ]
    );
    assert_eq!(
        reason(inspect_formula_archive(&source, context(), options(&source)).unwrap_err()),
        InvalidReason::UnsupportedFormula
    );

    let external = formula(&[node(28, |_| {})]);
    assert_eq!(
        reason(
            inspect_formula_dependencies_with_visitor(
                &external,
                context(),
                options(&external),
                &mut DependencyFacts::default()
            )
            .unwrap_err()
        ),
        InvalidReason::ExternalOwner
    );

    let hidden_local = formula(&[node(20, |node| {
        let mut reference = Vec::new();
        varint(&mut reference, 1, 2);
        varint(&mut reference, 2, 3);
        varint(&mut reference, 3, 0);
        varint(&mut reference, 4, 0);
        bytes(node, 15, &reference);
    })]);
    let mut hidden_facts = DependencyFacts::default();
    assert_eq!(
        reason(
            inspect_formula_dependencies_with_visitor(
                &hidden_local,
                context(),
                options(&hidden_local),
                &mut hidden_facts
            )
            .unwrap_err()
        ),
        InvalidReason::UnsupportedFormula
    );
    assert_eq!(hidden_facts.calls, 0);
}

#[test]
fn dependency_max_minus_one_preempts_unsupported_and_precedent_callbacks() {
    let source = formula(&[
        node(19, |node| bytes(node, 6, b"x")),
        node(17, |node| fixed64(node, 4, 1.0f64.to_bits())),
    ]);
    let report = inspect_formula_dependencies_with_visitor(
        &source,
        context(),
        options(&source),
        &mut DependencyFacts::default(),
    )
    .unwrap();
    for limited in [
        DecodeOptions::new(
            source.len(),
            report.fields() - 1,
            report.work(),
            report.max_depth(),
            report.node_count(),
            report.text_bytes(),
        ),
        DecodeOptions::new(
            source.len(),
            report.fields(),
            report.work() - 1,
            report.max_depth(),
            report.node_count(),
            report.text_bytes(),
        ),
        DecodeOptions::new(
            source.len(),
            report.fields(),
            report.work(),
            report.max_depth(),
            report.node_count() - 1,
            report.text_bytes(),
        ),
    ] {
        let mut facts = DependencyFacts::default();
        let error =
            inspect_formula_dependencies_with_visitor(&source, context(), limited, &mut facts)
                .unwrap_err();
        assert!(error.resource_limit().is_some());
        assert_eq!(facts.calls, 0);
    }
}

#[test]
fn native_decimal_number_shape_is_local_but_reference_bearing_near_shape_refuses() {
    let decimal = formula(&[node(17, |node| {
        fixed64(node, 4, 1.25f64.to_bits());
        varint(node, 42, 1);
        varint(node, 43, 2);
    })]);
    let mut facts = DependencyFacts::default();
    let report = inspect_formula_dependencies_with_visitor(
        &decimal,
        context(),
        options(&decimal),
        &mut facts,
    )
    .unwrap();
    assert_eq!(report.unsupported_local_count(), 1);
    assert_eq!(facts.unsupported[0].node_type(), 17);
    assert_eq!(
        reason(inspect_formula_archive(&decimal, context(), options(&decimal)).unwrap_err()),
        InvalidReason::UnsupportedFormula
    );

    let hidden_reference = formula(&[node(17, |node| {
        fixed64(node, 4, 1.25f64.to_bits());
        varint(node, 42, 1);
        varint(node, 43, 2);
        let mut reference = Vec::new();
        varint(&mut reference, 1, 2);
        varint(&mut reference, 2, 3);
        varint(&mut reference, 3, 0);
        varint(&mut reference, 4, 0);
        bytes(node, 15, &reference);
    })]);
    let mut hidden_facts = DependencyFacts::default();
    assert_eq!(
        reason(
            inspect_formula_dependencies_with_visitor(
                &hidden_reference,
                context(),
                options(&hidden_reference),
                &mut hidden_facts
            )
            .unwrap_err()
        ),
        InvalidReason::UnsupportedFormula
    );
    assert_eq!(hidden_facts.calls, 0);
}

#[test]
fn exact_limits_are_inclusive_and_max_minus_one_preempts_callbacks() {
    let source = formula(&[
        node(17, |node| fixed64(node, 4, 1.0f64.to_bits())),
        node(32, |node| bytes(node, 25, b" ")),
    ]);
    let report = decode_formula_archive_with_visitor(
        &source,
        context(),
        options(&source),
        &mut Calls::default(),
    )
    .unwrap();
    let inspection = inspect_formula_archive(&source, context(), options(&source)).unwrap();
    assert_eq!(inspection.node_count(), report.node_count());
    assert_eq!(inspection.fields() * 2, report.fields());
    assert_eq!(inspection.work() * 2, report.work());
    let exact = DecodeOptions::new(
        source.len(),
        report.fields(),
        report.work(),
        report.max_depth(),
        report.node_count(),
        report.text_bytes(),
    );
    assert!(
        decode_formula_archive_with_visitor(&source, context(), exact, &mut Calls::default())
            .is_ok()
    );
    let limited = [
        DecodeOptions::new(
            source.len() - 1,
            report.fields(),
            report.work(),
            report.max_depth(),
            report.node_count(),
            report.text_bytes(),
        ),
        DecodeOptions::new(
            source.len(),
            report.fields() - 1,
            report.work(),
            report.max_depth(),
            report.node_count(),
            report.text_bytes(),
        ),
        DecodeOptions::new(
            source.len(),
            report.fields(),
            report.work() - 1,
            report.max_depth(),
            report.node_count(),
            report.text_bytes(),
        ),
        DecodeOptions::new(
            source.len(),
            report.fields(),
            report.work(),
            report.max_depth(),
            report.node_count() - 1,
            report.text_bytes(),
        ),
        DecodeOptions::new(
            source.len(),
            report.fields(),
            report.work(),
            report.max_depth(),
            report.node_count(),
            report.text_bytes() - 1,
        ),
    ];
    for options in limited {
        let mut calls = Calls::default();
        let error = decode_formula_archive_with_visitor(&source, context(), options, &mut calls)
            .unwrap_err();
        assert!(error.resource_limit().is_some());
        assert_eq!(calls.0, 0);
    }
}

#[test]
fn four_thousand_to_eight_thousand_nodes_scale_below_two_point_two() {
    fn run(count: usize) -> DecodeReport {
        let nodes = (0..count)
            .map(|index| node(17, |node| fixed64(node, 4, (index as f64).to_bits())))
            .collect::<Vec<_>>();
        let source = formula(&nodes);
        decode_formula_archive_with_visitor(
            &source,
            context(),
            options(&source),
            &mut Calls::default(),
        )
        .unwrap()
    }
    let four = run(4_096);
    let eight = run(8_192);
    assert_eq!(eight.node_count(), four.node_count() * 2);
    assert!(eight.fields() * 100 <= four.fields() * 220);
    assert!(eight.work() * 100 <= four.work() * 220);
    assert!(eight.text_bytes() * 100 <= four.text_bytes().max(1) * 220);
    assert_eq!(eight.allocations(), 0);
}
