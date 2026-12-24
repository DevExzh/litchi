use super::*;

#[test]
fn appended_owner_table_model_rewrite_accounts_candidate_verification() {
    let source = table_model_source();
    let options = options(&source);
    let model = decode_table_model(&source, options).expect("model");
    let owner = HiddenStatesOwnerSnapshot::new(UuidSnapshot::new(99, 100), []).expect("owner");
    let desired = model.with_hidden_states_owner(Some(owner));
    let prepared = prepare_table_model_rewrite(&source, &desired, options).expect("prepare");
    let requirements = prepared.execution_requirements();

    // The old output-size scratch estimate stopped at 1,695 bytes for
    // this shape and then exposed a depth-three candidate.  Both limits
    // now include the appended owner verification pass.
    assert!(requirements.scratch_bytes() >= 1_960);
    assert!(requirements.max_depth() >= 3);
    prepared
        .clone()
        .execute(RewriteExecutionLimits::exact(requirements))
        .expect("inclusive exact limits");

    let cases = [
        (
            RewriteExecutionLimits::exact(requirements)
                .with_output_bytes(requirements.output_bytes() - 1),
            DecodeLimit::OutputBytes {
                observed: requirements.output_bytes(),
                maximum: requirements.output_bytes() - 1,
            },
        ),
        (
            RewriteExecutionLimits::exact(requirements).with_fields(requirements.fields() - 1),
            DecodeLimit::Fields {
                observed: requirements.fields(),
                maximum: requirements.fields() - 1,
            },
        ),
        (
            RewriteExecutionLimits::exact(requirements)
                .with_work_bytes(requirements.work_bytes() - 1),
            DecodeLimit::WorkBytes {
                observed: requirements.work_bytes(),
                maximum: requirements.work_bytes() - 1,
            },
        ),
        (
            RewriteExecutionLimits::exact(requirements)
                .with_max_depth(requirements.max_depth() - 1),
            DecodeLimit::Nesting {
                observed: requirements.max_depth(),
                maximum: requirements.max_depth() - 1,
            },
        ),
        (
            RewriteExecutionLimits::exact(requirements)
                .with_allocations(requirements.allocations() - 1),
            DecodeLimit::Allocations {
                observed: requirements.allocations(),
                maximum: requirements.allocations() - 1,
            },
        ),
        (
            RewriteExecutionLimits::exact(requirements)
                .with_retained_bytes(requirements.retained_bytes() - 1),
            DecodeLimit::RetainedBytes {
                observed: requirements.retained_bytes(),
                maximum: requirements.retained_bytes() - 1,
            },
        ),
        (
            RewriteExecutionLimits::exact(requirements)
                .with_scratch_bytes(requirements.scratch_bytes() - 1),
            DecodeLimit::ScratchBytes {
                observed: requirements.scratch_bytes(),
                maximum: requirements.scratch_bytes() - 1,
            },
        ),
    ];
    for (limits, expected) in cases {
        let error = prepared
            .clone()
            .execute(limits)
            .expect_err("one below an execution requirement");
        assert_eq!(error.resource_limit(), Some(expected));
    }
}

#[test]
fn appended_table_info_field_accounts_candidate_verification() {
    let reference = ReferenceSnapshot::new(NonZeroU64::new(41).expect("reference"));
    let source = table_info_source(reference);
    let options = options(&source);
    let desired = TableInfoSnapshot::new(reference)
        .with_hidden_states_uuid(Some(UuidSnapshot::new(101, 102)));
    let prepared = prepare_table_info_rewrite(&source, &desired, options).expect("prepare");
    let requirements = prepared.execution_requirements();
    prepared
        .clone()
        .execute(RewriteExecutionLimits::exact(requirements))
        .expect("inclusive exact limits");
    let cases = [
        (
            RewriteExecutionLimits::exact(requirements)
                .with_output_bytes(requirements.output_bytes() - 1),
            DecodeLimit::OutputBytes {
                observed: requirements.output_bytes(),
                maximum: requirements.output_bytes() - 1,
            },
        ),
        (
            RewriteExecutionLimits::exact(requirements).with_fields(requirements.fields() - 1),
            DecodeLimit::Fields {
                observed: requirements.fields(),
                maximum: requirements.fields() - 1,
            },
        ),
        (
            RewriteExecutionLimits::exact(requirements)
                .with_work_bytes(requirements.work_bytes() - 1),
            DecodeLimit::WorkBytes {
                observed: requirements.work_bytes(),
                maximum: requirements.work_bytes() - 1,
            },
        ),
        (
            RewriteExecutionLimits::exact(requirements)
                .with_max_depth(requirements.max_depth() - 1),
            DecodeLimit::Nesting {
                observed: requirements.max_depth(),
                maximum: requirements.max_depth() - 1,
            },
        ),
        (
            RewriteExecutionLimits::exact(requirements)
                .with_allocations(requirements.allocations() - 1),
            DecodeLimit::Allocations {
                observed: requirements.allocations(),
                maximum: requirements.allocations() - 1,
            },
        ),
        (
            RewriteExecutionLimits::exact(requirements)
                .with_retained_bytes(requirements.retained_bytes() - 1),
            DecodeLimit::RetainedBytes {
                observed: requirements.retained_bytes(),
                maximum: requirements.retained_bytes() - 1,
            },
        ),
        (
            RewriteExecutionLimits::exact(requirements)
                .with_scratch_bytes(requirements.scratch_bytes() - 1),
            DecodeLimit::ScratchBytes {
                observed: requirements.scratch_bytes(),
                maximum: requirements.scratch_bytes() - 1,
            },
        ),
    ];
    for (limits, expected) in cases {
        let error = prepared
            .clone()
            .execute(limits)
            .expect_err("one below an execution requirement");
        assert_eq!(error.resource_limit(), Some(expected));
    }
}

#[test]
fn appended_owner_with_nested_states_replays_exact_requirements() {
    let source = table_model_source();
    let options = DecodeOptions::new(
        source.len(),
        source.len().saturating_mul(4),
        source.len().saturating_mul(64).max(128),
        source.len().saturating_mul(512).max(512),
        16,
        128,
    )
    .with_max_allocations(16_384)
    .with_max_retained_bytes(1_000_000)
    .with_max_scratch_bytes(1_000_000);
    let model = decode_table_model(&source, options).expect("model");
    let state =
        RowOrColumnStateSnapshot::new(UuidSnapshot::new(20, 21)).with_user_hidden(Some(true));
    let column =
        HiddenStateExtentSnapshot::new(UuidSnapshot::new(30, 31), AxisDirection::Column, [])
            .expect("column");
    let row =
        HiddenStateExtentSnapshot::new(UuidSnapshot::new(32, 33), AxisDirection::Row, [state])
            .expect("row");
    let hidden = HiddenStatesSnapshot::new(UuidSnapshot::new(40, 41), column, row);
    let owner = HiddenStatesOwnerSnapshot::new(UuidSnapshot::new(50, 51), [hidden]).expect("owner");
    let desired = model.with_hidden_states_owner(Some(owner));
    let prepared = prepare_table_model_rewrite(&source, &desired, options).expect("prepare");
    let requirements = prepared.execution_requirements();
    assert!(requirements.max_depth() >= 6);
    assert!(requirements.states() > 0);
    prepared
        .clone()
        .execute(RewriteExecutionLimits::exact(requirements))
        .expect("inclusive exact limits");

    let cases = [
        (
            RewriteExecutionLimits::exact(requirements)
                .with_output_bytes(requirements.output_bytes() - 1),
            DecodeLimit::OutputBytes {
                observed: requirements.output_bytes(),
                maximum: requirements.output_bytes() - 1,
            },
        ),
        (
            RewriteExecutionLimits::exact(requirements).with_fields(requirements.fields() - 1),
            DecodeLimit::Fields {
                observed: requirements.fields(),
                maximum: requirements.fields() - 1,
            },
        ),
        (
            RewriteExecutionLimits::exact(requirements)
                .with_work_bytes(requirements.work_bytes() - 1),
            DecodeLimit::WorkBytes {
                observed: requirements.work_bytes(),
                maximum: requirements.work_bytes() - 1,
            },
        ),
        (
            RewriteExecutionLimits::exact(requirements)
                .with_max_depth(requirements.max_depth() - 1),
            DecodeLimit::Nesting {
                observed: requirements.max_depth(),
                maximum: requirements.max_depth() - 1,
            },
        ),
        (
            RewriteExecutionLimits::exact(requirements).with_states(requirements.states() - 1),
            DecodeLimit::States {
                observed: requirements.states(),
                maximum: requirements.states() - 1,
            },
        ),
        (
            RewriteExecutionLimits::exact(requirements)
                .with_allocations(requirements.allocations() - 1),
            DecodeLimit::Allocations {
                observed: requirements.allocations(),
                maximum: requirements.allocations() - 1,
            },
        ),
        (
            RewriteExecutionLimits::exact(requirements)
                .with_retained_bytes(requirements.retained_bytes() - 1),
            DecodeLimit::RetainedBytes {
                observed: requirements.retained_bytes(),
                maximum: requirements.retained_bytes() - 1,
            },
        ),
        (
            RewriteExecutionLimits::exact(requirements)
                .with_scratch_bytes(requirements.scratch_bytes() - 1),
            DecodeLimit::ScratchBytes {
                observed: requirements.scratch_bytes(),
                maximum: requirements.scratch_bytes() - 1,
            },
        ),
    ];
    for (limits, expected) in cases {
        let error = prepared
            .clone()
            .execute(limits)
            .expect_err("one below an execution requirement");
        assert_eq!(error.resource_limit(), Some(expected));
    }
}

#[test]
fn appended_owner_wide_unknown_source_replays_exact_requirements() {
    for unknown_count in [1usize, 2, 4, 8, 16, 32, 64, 128] {
        let mut source = table_model_source();
        for _ in 0..unknown_count {
            source.extend_from_slice(&varint_field(100, 0));
        }
        let options = options(&source);
        let model = decode_table_model(&source, options).expect("model");
        let owner = HiddenStatesOwnerSnapshot::new(UuidSnapshot::new(99, 100), []).expect("owner");
        let desired = model.with_hidden_states_owner(Some(owner));
        let prepared = prepare_table_model_rewrite(&source, &desired, options).expect("prepare");
        let requirements = prepared.execution_requirements();
        prepared
            .execute(RewriteExecutionLimits::exact(requirements))
            .unwrap_or_else(|error| panic!("unknown_count={unknown_count}: {error}"));
    }
}

#[test]
fn matched_table_model_owner_row_uuid_unknowns_replay_exact_requirements() {
    for unknown_count in [1usize, 6, 32, 128] {
        let mut row_uuid = uuid(20, 21);
        for index in 0..unknown_count {
            row_uuid.extend_from_slice(&varint_field(
                100 + u32::try_from(index).expect("unknown field number"),
                index as u64,
            ));
        }
        let mut row_state = field(ROW_STATE_UID_FIELD, &row_uuid);
        row_state.extend_from_slice(&varint_field(ROW_STATE_USER_HIDDEN_FIELD, 1));

        let mut column_extent = field(EXTENT_UID_FIELD, &uuid(30, 31));
        column_extent.extend_from_slice(&varint_field(
            EXTENT_DIRECTION_FIELD,
            AxisDirection::Column.native_value() as u64,
        ));
        let mut row_extent = field(EXTENT_UID_FIELD, &uuid(32, 33));
        row_extent.extend_from_slice(&field(EXTENT_BASE_STATES_FIELD, &row_state));
        row_extent.extend_from_slice(&varint_field(
            EXTENT_DIRECTION_FIELD,
            AxisDirection::Row.native_value() as u64,
        ));

        let mut hidden_states = field(STATE_UID_FIELD, &uuid(40, 41));
        hidden_states.extend_from_slice(&field(STATE_COLUMN_EXTENT_FIELD, &column_extent));
        hidden_states.extend_from_slice(&field(STATE_ROW_EXTENT_FIELD, &row_extent));

        let mut owner = field(OWNER_UID_FIELD, &uuid(50, 51));
        owner.extend_from_slice(&field(OWNER_STATES_FIELD, &hidden_states));

        let mut source = table_model_source();
        source.extend_from_slice(&field(TABLE_MODEL_HIDDEN_STATES_OWNER_FIELD, &owner));
        let options = options(&source);
        let model = decode_table_model(&source, options)
            .unwrap_or_else(|error| panic!("unknown_count={unknown_count}: decode: {error}"));
        let desired_owner = model.hidden_states_owner().cloned();
        let desired = model.with_hidden_states_owner(desired_owner);
        let prepared = prepare_table_model_rewrite(&source, &desired, options)
            .unwrap_or_else(|error| panic!("unknown_count={unknown_count}: prepare: {error}"));
        let requirements = prepared.execution_requirements();
        prepared
            .clone()
            .execute(RewriteExecutionLimits::exact(requirements))
            .unwrap_or_else(|error| {
                panic!(
                    "unknown_count={unknown_count}: exact execution: {error}; limit={:?}",
                    error.resource_limit()
                )
            });

        let error = prepared
            .clone()
            .execute(
                RewriteExecutionLimits::exact(requirements).with_fields(requirements.fields() - 1),
            )
            .expect_err("one below the aggregate field requirement");
        assert_eq!(
            error.resource_limit(),
            Some(DecodeLimit::Fields {
                observed: requirements.fields(),
                maximum: requirements.fields() - 1,
            }),
            "unknown_count={unknown_count}"
        );

        let error = prepared
            .execute(
                RewriteExecutionLimits::exact(requirements)
                    .with_work_bytes(requirements.work_bytes() - 1),
            )
            .expect_err("one below the aggregate work requirement");
        assert_eq!(
            error.resource_limit(),
            Some(DecodeLimit::WorkBytes {
                observed: requirements.work_bytes(),
                maximum: requirements.work_bytes() - 1,
            }),
            "unknown_count={unknown_count}"
        );
    }
}

#[test]
fn changed_nested_uuid_and_reference_unknowns_replay_exact_requirements() {
    let mut previous_requirement = None;
    for unknown_count in [1usize, 6, 32, 128] {
        let mut column_uuid = uuid(30, 31);
        let mut reference_payload = canonical_reference(ReferenceSnapshot::new(
            NonZeroU64::new(61).expect("source reference"),
        ))
        .expect("reference");
        for index in 0..unknown_count {
            let number = 100 + u32::try_from(index).expect("unknown field number");
            column_uuid.extend_from_slice(&varint_field(number, index as u64));
            reference_payload.extend_from_slice(&varint_field(number, index as u64));
        }

        let row_uuid = uuid(20, 21);
        let mut row_state = field(ROW_STATE_UID_FIELD, &row_uuid);
        row_state.extend_from_slice(&varint_field(ROW_STATE_USER_HIDDEN_FIELD, 1));

        let mut column_extent = field(EXTENT_UID_FIELD, &column_uuid);
        column_extent.extend_from_slice(&varint_field(
            EXTENT_DIRECTION_FIELD,
            AxisDirection::Column.native_value() as u64,
        ));
        let mut row_extent = field(EXTENT_UID_FIELD, &uuid(32, 33));
        row_extent.extend_from_slice(&field(EXTENT_BASE_STATES_FIELD, &row_state));
        row_extent.extend_from_slice(&varint_field(
            EXTENT_DIRECTION_FIELD,
            AxisDirection::Row.native_value() as u64,
        ));
        row_extent.extend_from_slice(&field(EXTENT_FILTER_SET_FIELD, &reference_payload));

        let mut hidden_states = field(STATE_UID_FIELD, &uuid(40, 41));
        hidden_states.extend_from_slice(&field(STATE_COLUMN_EXTENT_FIELD, &column_extent));
        hidden_states.extend_from_slice(&field(STATE_ROW_EXTENT_FIELD, &row_extent));

        let mut owner = field(OWNER_UID_FIELD, &uuid(50, 51));
        owner.extend_from_slice(&field(OWNER_STATES_FIELD, &hidden_states));

        let mut source = table_model_source();
        source.extend_from_slice(&field(TABLE_MODEL_HIDDEN_STATES_OWNER_FIELD, &owner));
        let options = options(&source);
        let model = decode_table_model(&source, options)
            .unwrap_or_else(|error| panic!("unknown_count={unknown_count}: decode: {error}"));
        let source_owner = model
            .hidden_states_owner()
            .expect("source hidden-state owner");
        let source_hidden = source_owner.hidden_states()[0].clone();
        let desired_column = HiddenStateExtentSnapshot::new(
            UuidSnapshot::new(130, 131),
            AxisDirection::Column,
            source_hidden
                .column_hidden_state_extent()
                .base_hidden_states()
                .iter()
                .copied(),
        )
        .expect("desired column extent");
        let desired_row = HiddenStateExtentSnapshot::new(
            source_hidden
                .row_hidden_state_extent()
                .hidden_state_extent_uid(),
            AxisDirection::Row,
            source_hidden
                .row_hidden_state_extent()
                .base_hidden_states()
                .iter()
                .copied(),
        )
        .expect("desired row extent")
        .with_filter_set(Some(ReferenceSnapshot::new(
            NonZeroU64::new(62).expect("desired reference"),
        )));
        let desired_hidden = HiddenStatesSnapshot::new(
            source_hidden.hidden_states_uid(),
            desired_column,
            desired_row,
        );
        let desired_owner =
            HiddenStatesOwnerSnapshot::new(source_owner.owner_uid(), [desired_hidden])
                .expect("desired owner");
        let desired = model.with_hidden_states_owner(Some(desired_owner));
        let prepared = prepare_table_model_rewrite(&source, &desired, options)
            .unwrap_or_else(|error| panic!("unknown_count={unknown_count}: prepare: {error}"));
        let requirements = prepared.execution_requirements();
        if let Some((previous_count, previous_fields)) = previous_requirement {
            let additional_unknowns = unknown_count - previous_count;
            let minimum_delta = additional_unknowns * 2 * 19;
            assert!(
                requirements.fields() - previous_fields >= minimum_delta,
                "unknown_count={unknown_count}: field delta {} is below the analytical minimum {minimum_delta}",
                requirements.fields() - previous_fields
            );
        }
        previous_requirement = Some((unknown_count, requirements.fields()));
        prepared
            .clone()
            .execute(RewriteExecutionLimits::exact(requirements))
            .unwrap_or_else(|error| {
                panic!(
                    "unknown_count={unknown_count}: exact execution: {error}; limit={:?}",
                    error.resource_limit()
                )
            });

        let error = prepared
            .clone()
            .execute(
                RewriteExecutionLimits::exact(requirements).with_fields(requirements.fields() - 1),
            )
            .expect_err("one below the aggregate field requirement");
        assert_eq!(
            error.resource_limit(),
            Some(DecodeLimit::Fields {
                observed: requirements.fields(),
                maximum: requirements.fields() - 1,
            }),
            "unknown_count={unknown_count}"
        );

        let error = prepared
            .execute(
                RewriteExecutionLimits::exact(requirements)
                    .with_work_bytes(requirements.work_bytes() - 1),
            )
            .expect_err("one below the aggregate work requirement");
        assert_eq!(
            error.resource_limit(),
            Some(DecodeLimit::WorkBytes {
                observed: requirements.work_bytes(),
                maximum: requirements.work_bytes() - 1,
            }),
            "unknown_count={unknown_count}"
        );
    }
}

#[test]
fn many_empty_hidden_states_replay_exact_requirements() {
    let source_owner =
        HiddenStatesOwnerSnapshot::new(UuidSnapshot::new(90, 91), []).expect("owner");
    let source = canonical_owner(&source_owner).expect("owner bytes");
    let options = DecodeOptions::new(256, 1_000_000, 1_000_000, 10_000_000, 16, 1_000_000)
        .with_max_allocations(1_000_000)
        .with_max_retained_bytes(10_000_000)
        .with_max_scratch_bytes(10_000_000);

    for count in [1usize, 4, 16, 64, 256] {
        let mut hidden_states = Vec::with_capacity(count);
        for index in 0..count {
            let index = index as u64;
            let column = HiddenStateExtentSnapshot::new(
                UuidSnapshot::new(1_000 + index, 2_000),
                AxisDirection::Column,
                [],
            )
            .expect("column extent");
            let row = HiddenStateExtentSnapshot::new(
                UuidSnapshot::new(3_000 + index, 4_000),
                AxisDirection::Row,
                [],
            )
            .expect("row extent");
            hidden_states.push(HiddenStatesSnapshot::new(
                UuidSnapshot::new(5_000 + index, 6_000),
                column,
                row,
            ));
        }
        let desired = HiddenStatesOwnerSnapshot::new(source_owner.owner_uid(), hidden_states)
            .expect("desired owner");
        let prepared = prepare_hidden_states_owner_rewrite(&source, &desired, options)
            .unwrap_or_else(|error| panic!("count={count}: prepare failed: {error}"));
        let requirements = prepared.execution_requirements();
        prepared
            .execute(RewriteExecutionLimits::exact(requirements))
            .unwrap_or_else(|error| {
                panic!(
                    "count={count}: exact execution failed: {error}; limit={:?}",
                    error.resource_limit()
                )
            });
    }
}

#[test]
fn many_source_rows_rewrite_to_empty_replays_exact_field_requirements() {
    for row_count in [1usize, 4, 16, 64, 256] {
        let mut rows = Vec::with_capacity(row_count);
        for index in 0..row_count {
            let index = index as u64;
            rows.push(
                RowOrColumnStateSnapshot::new(UuidSnapshot::new(1_000 + index, 2_000))
                    .with_user_hidden(Some(true))
                    .with_filtered(Some(false))
                    .with_pivot_hidden(Some(true)),
            );
        }
        let column =
            HiddenStateExtentSnapshot::new(UuidSnapshot::new(11, 20), AxisDirection::Column, [])
                .expect("column extent");
        let row =
            HiddenStateExtentSnapshot::new(UuidSnapshot::new(12, 20), AxisDirection::Row, rows)
                .expect("row extent");
        let hidden = HiddenStatesSnapshot::new(UuidSnapshot::new(13, 20), column, row);
        let source_owner = HiddenStatesOwnerSnapshot::new(UuidSnapshot::new(14, 20), [hidden])
            .expect("source owner");
        let source = canonical_owner(&source_owner).expect("source owner bytes");

        let desired_column =
            HiddenStateExtentSnapshot::new(UuidSnapshot::new(11, 20), AxisDirection::Column, [])
                .expect("desired column extent");
        let desired_row =
            HiddenStateExtentSnapshot::new(UuidSnapshot::new(12, 20), AxisDirection::Row, [])
                .expect("desired row extent");
        let desired_hidden =
            HiddenStatesSnapshot::new(UuidSnapshot::new(13, 20), desired_column, desired_row);
        let desired_owner =
            HiddenStatesOwnerSnapshot::new(UuidSnapshot::new(14, 20), [desired_hidden])
                .expect("desired owner");
        let options = DecodeOptions::new(
            source.len(),
            source.len().saturating_mul(4).max(1),
            source.len().saturating_mul(128).max(256),
            source.len().saturating_mul(512).max(1_024),
            16,
            1_000_000,
        )
        .with_max_allocations(1_000_000)
        .with_max_retained_bytes(source.len().saturating_mul(16).max(1_024))
        .with_max_scratch_bytes(source.len().saturating_mul(512).max(1_024));
        let prepared = prepare_hidden_states_owner_rewrite(&source, &desired_owner, options)
            .unwrap_or_else(|error| panic!("row_count={row_count}: prepare: {error}"));
        let requirements = prepared.execution_requirements();
        prepared
            .clone()
            .execute(RewriteExecutionLimits::exact(requirements))
            .unwrap_or_else(|error| panic!("row_count={row_count}: exact: {error}"));

        let limits =
            RewriteExecutionLimits::exact(requirements).with_fields(requirements.fields() - 1);
        let error = prepared
            .execute(limits)
            .expect_err("one below the field requirement");
        assert_eq!(
            error.resource_limit(),
            Some(DecodeLimit::Fields {
                observed: requirements.fields(),
                maximum: requirements.fields() - 1,
            }),
            "row_count={row_count}"
        );
    }
}
