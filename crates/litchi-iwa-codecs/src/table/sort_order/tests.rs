use super::*;

fn options(source: &[u8]) -> DecodeOptions {
    DecodeOptions::for_source(source)
        .with_max_columns(8)
        .with_max_rules(8)
}

fn model(payload: &[u8]) -> Vec<u8> {
    let mut output = vec![0x22, 0x01, 0x78];
    output.extend_from_slice(&[0xe2, 0x02, payload.len() as u8]);
    output.extend_from_slice(payload);
    output.extend_from_slice(&[0xea, 0x02, 0x01, 0x7f]);
    output
}

fn sort(scope: u8, rules: &[(u8, u8)]) -> Vec<u8> {
    let mut output = vec![8, scope];
    for (column, direction) in rules {
        output.extend_from_slice(&[0x12, 0x04, 8, *column, 16, *direction]);
    }
    output
}

#[test]
fn decode_and_rewrite_preserve_tracker_and_unknowns() {
    let source = model(&sort(0, &[(1, 0)]));
    let (decoded, _) = decode_table_sort_order_with_report(&source, options(&source)).unwrap();
    assert_eq!(
        decoded.as_ref().unwrap().rules()[0],
        SortRule::new(1, SortDirection::Ascending)
    );
    let desired = SortOrderSnapshot::new(
        SortScope::SelectedRows,
        [SortRule::new(2, SortDirection::Descending)],
    )
    .unwrap();
    let output = rewrite_table_sort_order(&source, Some(desired), options(&source)).unwrap();
    assert!(
        output
            .bytes()
            .windows(4)
            .any(|window| window == [0xea, 0x02, 0x01, 0x7f])
    );
    assert_eq!(
        decode_table_sort_order(output.bytes(), options(output.bytes()))
            .unwrap()
            .unwrap()
            .scope(),
        SortScope::SelectedRows
    );
    let back = SortOrderSnapshot::new(
        SortScope::EntireTable,
        [SortRule::new(2, SortDirection::Descending)],
    )
    .unwrap();
    let output =
        rewrite_table_sort_order(output.bytes(), Some(back), options(output.bytes())).unwrap();
    assert_eq!(
        decode_table_sort_order(output.bytes(), options(output.bytes()))
            .unwrap()
            .unwrap()
            .scope(),
        SortScope::EntireTable
    );
}

#[test]
fn clear_keeps_scope_and_unknown_payload_marker() {
    let mut payload = sort(1, &[]);
    payload.extend_from_slice(&[0x98, 0x06, 0x81, 0x00]);
    let source = model(&payload);
    assert_eq!(
        decode_table_sort_order(&source, options(&source)).unwrap(),
        None
    );
    let output = rewrite_table_sort_order(&source, None, options(&source)).unwrap();
    assert_eq!(output.bytes(), source.as_slice());
}

#[test]
fn unknown_overlong_scalar_and_balanced_group_round_trip() {
    let mut payload = sort(0, &[(1, 0)]);
    payload.extend_from_slice(&[0x98, 0x06, 0x81, 0x00, 0x9b, 0x06, 0x08, 0x07, 0x9c, 0x06]);
    let source = model(&payload);
    let decoded = decode_table_sort_order(&source, options(&source)).unwrap();
    assert!(decoded.is_some());
    let desired = SortOrderSnapshot::new(
        SortScope::EntireTable,
        [SortRule::new(1, SortDirection::Descending)],
    )
    .unwrap();
    let output = rewrite_table_sort_order(&source, Some(desired), options(&source)).unwrap();
    assert!(
        output
            .bytes()
            .windows(4)
            .any(|window| window == [0x98, 0x06, 0x81, 0x00])
    );
    assert!(
        output
            .bytes()
            .windows(4)
            .any(|window| window == [0x9b, 0x06, 0x08, 0x07])
    );
}

#[test]
fn prepared_exact_limits_fail_before_output_allocation() {
    let source = model(&sort(0, &[(1, 0)]));
    let desired = SortOrderSnapshot::new(
        SortScope::EntireTable,
        [SortRule::new(2, SortDirection::Ascending)],
    )
    .unwrap();
    let prepared =
        prepare_table_sort_order_rewrite(&source, Some(desired), options(&source)).unwrap();
    let requirements = prepared.execution_requirements();
    assert_eq!(
        prepared.prepare_report().output_bytes(),
        requirements.output_bytes
    );
    assert!(
        prepared
            .clone()
            .execute(
                requirements
                    .exact()
                    .with_output_bytes(requirements.output_bytes - 1)
            )
            .is_err()
    );
    assert!(
        prepared
            .clone()
            .execute(
                requirements
                    .exact()
                    .with_allocations(requirements.allocations.saturating_sub(1))
            )
            .is_err()
    );
    assert!(
        prepared
            .clone()
            .execute(
                requirements
                    .exact()
                    .with_scratch_bytes(requirements.scratch_bytes.saturating_sub(1))
            )
            .is_err()
    );
    assert!(prepared.execute(requirements.exact()).is_ok());
}

#[test]
fn prepared_requirements_replay_every_execution_axis_exactly() {
    let source = model(&sort(0, &[(1, 0)]));
    let desired = SortOrderSnapshot::new(
        SortScope::SelectedRows,
        [SortRule::new(2, SortDirection::Descending)],
    )
    .unwrap();
    let prepared =
        prepare_table_sort_order_rewrite(&source, Some(desired), options(&source)).unwrap();
    let requirements = prepared.execution_requirements();
    assert!(requirements.output_bytes > 0);
    assert!(requirements.fields > 0);
    assert!(requirements.work_bytes > 0);
    assert!(requirements.max_depth > 0);
    assert!(requirements.rules > 0);
    assert!(requirements.allocations > 0);
    assert!(requirements.retained_bytes > 0);
    assert!(requirements.scratch_bytes > 0);

    let cases = [
        (
            prepared.clone().execute(
                requirements
                    .exact()
                    .with_output_bytes(requirements.output_bytes - 1),
            ),
            DecodeLimit::OutputBytes {
                observed: requirements.output_bytes,
                maximum: requirements.output_bytes - 1,
            },
        ),
        (
            prepared
                .clone()
                .execute(requirements.exact().with_fields(requirements.fields - 1)),
            DecodeLimit::Fields {
                observed: requirements.fields,
                maximum: requirements.fields - 1,
            },
        ),
        (
            prepared.clone().execute(
                requirements
                    .exact()
                    .with_work_bytes(requirements.work_bytes - 1),
            ),
            DecodeLimit::WorkBytes {
                observed: requirements.work_bytes,
                maximum: requirements.work_bytes - 1,
            },
        ),
        (
            prepared.clone().execute(
                requirements
                    .exact()
                    .with_max_depth(requirements.max_depth - 1),
            ),
            DecodeLimit::Nesting {
                observed: requirements.max_depth,
                maximum: requirements.max_depth - 1,
            },
        ),
        (
            prepared
                .clone()
                .execute(requirements.exact().with_rules(requirements.rules - 1)),
            DecodeLimit::Rules {
                observed: requirements.rules,
                maximum: requirements.rules - 1,
            },
        ),
        (
            prepared.clone().execute(
                requirements
                    .exact()
                    .with_allocations(requirements.allocations - 1),
            ),
            DecodeLimit::Allocations {
                observed: requirements.allocations,
                maximum: requirements.allocations - 1,
            },
        ),
        (
            prepared.clone().execute(
                requirements
                    .exact()
                    .with_retained_bytes(requirements.retained_bytes - 1),
            ),
            DecodeLimit::RetainedBytes {
                observed: requirements.retained_bytes,
                maximum: requirements.retained_bytes - 1,
            },
        ),
        (
            prepared.clone().execute(
                requirements
                    .exact()
                    .with_scratch_bytes(requirements.scratch_bytes - 1),
            ),
            DecodeLimit::ScratchBytes {
                observed: requirements.scratch_bytes,
                maximum: requirements.scratch_bytes - 1,
            },
        ),
    ];
    for (result, expected) in cases {
        assert_eq!(result.unwrap_err().resource_limit(), Some(expected));
    }
    let output = prepared.execute(requirements.exact()).unwrap();
    let report = output.report();
    assert_eq!(report.output_bytes(), requirements.output_bytes);
    assert_eq!(report.fields(), requirements.fields);
    assert_eq!(report.work_bytes(), requirements.work_bytes);
    assert_eq!(report.max_depth(), requirements.max_depth);
    assert_eq!(report.rules(), requirements.rules);
    assert_eq!(report.allocations(), requirements.allocations);
    assert_eq!(report.retained_bytes(), requirements.retained_bytes);
    assert_eq!(report.scratch_bytes(), requirements.scratch_bytes);
}

#[test]
fn preparation_rejects_each_source_and_semantic_ceiling_before_scratch() {
    let source = model(&sort(0, &[(1, 0)]));
    let desired = SortOrderSnapshot::new(
        SortScope::EntireTable,
        [SortRule::new(2, SortDirection::Ascending)],
    )
    .unwrap();
    let unrestricted =
        prepare_table_sort_order_rewrite(&source, Some(desired.clone()), options(&source)).unwrap();
    let requirements = unrestricted.execution_requirements();

    let input = decode_table_sort_order(
        &source,
        options(&source).with_max_input_bytes(source.len() - 1),
    )
    .unwrap_err();
    assert!(matches!(
        input.resource_limit(),
        Some(DecodeLimit::InputBytes { .. })
    ));
    let output = decode_table_sort_order(
        &source,
        options(&source).with_max_output_bytes(source.len() - 1),
    )
    .unwrap_err();
    assert!(matches!(
        output.resource_limit(),
        Some(DecodeLimit::OutputBytes { .. })
    ));

    let fields = prepare_table_sort_order_rewrite(
        &source,
        Some(desired.clone()),
        options(&source).with_max_fields(requirements.fields - 1),
    )
    .unwrap_err();
    assert!(matches!(
        fields.resource_limit(),
        Some(DecodeLimit::Fields { .. })
    ));
    let work = prepare_table_sort_order_rewrite(
        &source,
        Some(desired.clone()),
        options(&source).with_max_work_bytes(requirements.work_bytes - 1),
    )
    .unwrap_err();
    assert!(matches!(
        work.resource_limit(),
        Some(DecodeLimit::WorkBytes { .. })
    ));
    let rules = prepare_table_sort_order_rewrite(
        &source,
        Some(desired.clone()),
        options(&source).with_max_rules(0),
    )
    .unwrap_err();
    assert!(matches!(
        rules.resource_limit(),
        Some(DecodeLimit::Rules { .. })
    ));
    let columns = prepare_table_sort_order_rewrite(
        &source,
        Some(desired.clone()),
        options(&source).with_max_columns(2),
    )
    .unwrap_err();
    assert!(matches!(
        columns.resource_limit(),
        Some(DecodeLimit::Columns { .. })
    ));
    let allocations = prepare_table_sort_order_rewrite(
        &source,
        Some(desired),
        options(&source).with_max_allocations(requirements.allocations - 1),
    )
    .unwrap_err();
    assert!(matches!(
        allocations.resource_limit(),
        Some(DecodeLimit::Allocations { .. })
    ));

    let nested =
        prepare_table_sort_order_rewrite(&source, None, options(&source).with_recursion_limit(2))
            .unwrap_err();
    assert!(matches!(
        nested.resource_limit(),
        Some(DecodeLimit::Nesting { .. })
    ));
}

#[test]
fn malformed_known_duplicates_are_rejected() {
    let source = model(&[8, 0, 8, 1, 0x12, 0x04, 8, 0, 16, 0]);
    assert!(decode_table_sort_order(&source, options(&source)).is_err());
}

#[test]
fn field_span_reservation_tracks_fields_not_unknown_payload_size() {
    let payload_len = 64 * 1024;
    let mut source = Vec::new();
    source.push(0x52); // unknown field 10, length-delimited
    encode_varint(payload_len as u64, &mut source);
    source.resize(source.len() + payload_len, 0);

    let options = DecodeOptions::new(
        source.len(),
        source.len(),
        usize::MAX,
        source.len(),
        1,
        usize::MAX,
        usize::MAX,
    );
    let mut budget = Budget::new(options);
    let fields = scan_fields(&source, options, &mut budget, 1).unwrap();

    assert_eq!(fields.len(), 1);
    assert_eq!(budget.allocations, 1);
    assert_eq!(budget.scratch_bytes, size_of::<FieldSpan>());
}

#[test]
fn field_span_growth_charges_each_allocation_before_reserving() {
    let source = [8, 0, 8, 1];
    let options = DecodeOptions::new(
        source.len(),
        source.len(),
        usize::MAX,
        source.len(),
        1,
        usize::MAX,
        usize::MAX,
    )
    .with_max_allocations(1);
    let mut budget = Budget::new(options);
    let error = scan_fields(&source, options, &mut budget, 1).unwrap_err();

    assert_eq!(
        error.resource_limit(),
        Some(DecodeLimit::Allocations {
            observed: 2,
            maximum: 1,
        })
    );
    assert_eq!(budget.scratch_bytes, size_of::<FieldSpan>() * 2);
}

#[test]
fn zero_field_budget_reports_fields_before_span_growth() {
    let source = [8, 0];
    let options = DecodeOptions::new(source.len(), source.len(), 0, source.len(), 1, 1, 1);
    let error = decode_table_sort_order(&source, options).unwrap_err();

    assert_eq!(
        error.resource_limit(),
        Some(DecodeLimit::Fields {
            observed: 1,
            maximum: 0,
        })
    );
}

#[test]
fn field_span_growth_checks_scratch_before_allocation() {
    let options = DecodeOptions::new(1, 1, 1, 1, 1, 1, 1);
    let mut budget = Budget::new(options);
    budget.scratch_bytes = usize::MAX;
    let mut fields = Vec::new();
    let error = reserve_field_spans(&mut fields, 1, &mut budget).unwrap_err();

    assert!(matches!(error.kind, ErrorKind::Projection));
    assert_eq!(budget.allocations, 0);
    assert_eq!(fields.capacity(), 0);
}

#[test]
fn constructed_rule_iterators_are_bounded() {
    let error = SortOrderSnapshot::new(
        SortScope::EntireTable,
        (0u32..).map(|column| SortRule::new(column, SortDirection::Ascending)),
    )
    .unwrap_err();
    assert_eq!(
        error.resource_limit(),
        Some(DecodeLimit::Rules {
            observed: usize::MAX,
            maximum: MAX_CONSTRUCTED_RULES,
        })
    );

    struct UnknownInfinite {
        next_column: u32,
    }

    impl Iterator for UnknownInfinite {
        type Item = SortRule;

        fn next(&mut self) -> Option<Self::Item> {
            let column = self.next_column;
            self.next_column = self.next_column.saturating_add(1);
            Some(SortRule::new(column, SortDirection::Ascending))
        }

        fn size_hint(&self) -> (usize, Option<usize>) {
            (0, None)
        }
    }

    let error = SortOrderSnapshot::new(SortScope::EntireTable, UnknownInfinite { next_column: 0 })
        .unwrap_err();
    assert_eq!(
        error.resource_limit(),
        Some(DecodeLimit::Rules {
            observed: MAX_CONSTRUCTED_RULES + 1,
            maximum: MAX_CONSTRUCTED_RULES,
        })
    );

    struct OversizedHint;

    impl Iterator for OversizedHint {
        type Item = SortRule;

        fn next(&mut self) -> Option<Self::Item> {
            None
        }

        fn size_hint(&self) -> (usize, Option<usize>) {
            (MAX_CONSTRUCTED_RULES + 1, Some(MAX_CONSTRUCTED_RULES + 1))
        }
    }

    let error = SortOrderSnapshot::new(SortScope::EntireTable, OversizedHint).unwrap_err();
    assert_eq!(
        error.resource_limit(),
        Some(DecodeLimit::Rules {
            observed: MAX_CONSTRUCTED_RULES + 1,
            maximum: MAX_CONSTRUCTED_RULES,
        })
    );

    struct HugeUpperHint {
        yielded: bool,
    }

    impl Iterator for HugeUpperHint {
        type Item = SortRule;

        fn next(&mut self) -> Option<Self::Item> {
            if self.yielded {
                None
            } else {
                self.yielded = true;
                Some(SortRule::new(7, SortDirection::Ascending))
            }
        }

        fn size_hint(&self) -> (usize, Option<usize>) {
            (0, Some(usize::MAX))
        }
    }

    let snapshot =
        SortOrderSnapshot::new(SortScope::EntireTable, HugeUpperHint { yielded: false }).unwrap();
    assert_eq!(
        snapshot.rules(),
        &[SortRule::new(7, SortDirection::Ascending)]
    );
}
