use super::*;

#[test]
fn prepared_popup_list_append_refcount_remove_preserves_segments_and_unknowns() {
    let mut source = list_minimal();
    unknown_fields(&mut source, 91);
    let segment = reference(700);
    b(&mut source, 4, &segment);
    let append = TableDataListEntryAppend::string(9, 1, "Low");
    let plan = prepare_table_data_list_entry_rewrite(
        &source,
        TableDataListEntryMutation::Append(append),
        list_mutation_options(&source),
    )
    .unwrap();
    let requirements = plan.requirements();
    let (with_entry, report) = plan.execute(requirements.exact_limits()).unwrap();
    assert_eq!(report.output_bytes(), with_entry.len());
    assert_eq!(report.fields(), requirements.fields());
    assert_eq!(report.work_bytes(), requirements.work_bytes());
    assert_eq!(report.references(), requirements.references());
    assert_eq!(report.retained_bytes(), requirements.retained_bytes());
    assert_eq!(with_entry[..2], source[..2]);
    assert!(
        with_entry
            .windows(segment.len())
            .any(|window| window == segment)
    );

    let update = TableDataListEntryRefCountEdit::new(9, 1, 2);
    let (updated, update_report) = rewrite_table_data_list_entry(
        &with_entry,
        TableDataListEntryMutation::RefCount(update),
        list_mutation_options(&with_entry),
    )
    .unwrap();
    assert_eq!(update_report.output_bytes(), updated.len());

    let remove = TableDataListEntryRemovalSpec::string(9, 2, "Low");
    let plan = prepare_table_data_list_entry_rewrite(
        &updated,
        TableDataListEntryMutation::Remove(remove),
        list_mutation_options(&updated),
    )
    .unwrap();
    let limits = plan.requirements().exact_limits();
    let (restored, removal_report) = plan.execute(limits).unwrap();
    assert_eq!(restored, source);
    assert_eq!(removal_report.output_bytes(), restored.len());
}

#[test]
fn prepared_format_list_append_uses_canonical_type_two_and_replays_report() {
    let mut source = list_minimal();
    source[1] = 2;
    let payload = [0x08, 0x80, 0x02]; // FormatStructArchive.format_type = 256.
    let append = TableDataListEntryAppend::format(11, 1, &payload);
    let plan = prepare_table_data_list_entry_rewrite(
        &source,
        TableDataListEntryMutation::Append(append),
        list_mutation_options(&source),
    )
    .expect("format list append plan");
    let requirements = plan.requirements();
    let (candidate, report) = plan
        .execute(requirements.exact_limits())
        .expect("format list append execute");
    let (snapshot, decoded_report) =
        decode_table_data_list_with_report(&candidate, list_mutation_options(&candidate))
            .expect("format list candidate");
    assert_eq!(snapshot.list_type(), 2);
    assert_eq!(report.output_bytes(), candidate.len());
    assert_eq!(report.fields(), requirements.fields());
    assert_eq!(report.work_bytes(), requirements.work_bytes());
    assert!(decoded_report.work_bytes() >= candidate.len());
    assert!(
        candidate
            .windows(payload.len())
            .any(|window| window == payload)
    );
}

#[test]
fn prepared_dense_format_append_atomically_advances_next_list_id() {
    let mut source = list_minimal();
    source[1] = 2;
    let payload = [0x08, 0x80, 0x02];
    let (mut source, _) = rewrite_table_data_list_entry(
        &source,
        TableDataListEntryMutation::Append(TableDataListEntryAppend::format(1, 1, &payload)),
        list_mutation_options(&source),
    )
    .expect("seed dense format list");
    unknown_fields(&mut source, 91);
    let segment = reference(700);
    b(&mut source, 4, &segment);

    let appended_payload = [0x08, 0x80, 0x02, 0x20, 0x03];
    let append =
        TableDataListEntryAppend::format(2, 1, &appended_payload).advance_next_list_id(2, 3);
    let plan = prepare_table_data_list_entry_rewrite(
        &source,
        TableDataListEntryMutation::Append(append),
        list_mutation_options(&source),
    )
    .expect("dense append plan");
    let requirements = plan.requirements();
    let (candidate, report) = plan
        .execute(requirements.exact_limits())
        .expect("dense append execute");
    let (snapshot, _) =
        decode_table_data_list_with_report(&candidate, list_mutation_options(&candidate))
            .expect("dense append candidate");
    assert_eq!(snapshot.next_list_id(), 3);
    assert_eq!(report.output_bytes(), candidate.len());
    assert!(
        candidate
            .windows(segment.len())
            .any(|window| window == segment)
    );

    for invalid in [
        TableDataListEntryAppend::format(2, 1, &appended_payload).advance_next_list_id(1, 2),
        TableDataListEntryAppend::format(2, 1, &appended_payload).advance_next_list_id(2, 4),
        TableDataListEntryAppend::format(1, 1, &appended_payload).advance_next_list_id(2, 3),
    ] {
        prepare_table_data_list_entry_rewrite(
            &source,
            TableDataListEntryMutation::Append(invalid),
            list_mutation_options(&source),
        )
        .expect_err("invalid cursor transition must fail closed");
    }
}

#[test]
fn mixed_control_list_dispatches_popup_and_neutral_cell_specs() {
    let mut source = list_minimal();
    source[1] = 12;
    let control_options = crate::table::cells::control::DecodeOptions::for_source(&[0; 128]);
    let cases = [
        (
            crate::table::cells::control::STEPPER_INTERACTION_TYPE,
            Some(0.0),
            Some(10.0),
            Some(1.0),
        ),
        (
            crate::table::cells::control::SLIDER_INTERACTION_TYPE,
            Some(-1.0),
            Some(1.0),
            Some(0.25),
        ),
        (
            crate::table::cells::control::STAR_RATING_INTERACTION_TYPE,
            Some(0.0),
            Some(5.0),
            Some(1.0),
        ),
        (
            crate::table::cells::control::CHECKBOX_INTERACTION_TYPE,
            None,
            None,
            None,
        ),
    ];
    let mut expected_interactions = Vec::new();
    for (offset, (interaction, minimum, maximum, increment)) in cases.into_iter().enumerate() {
        let payload = crate::table::cells::control::canonical_control_cell_spec(
            interaction,
            minimum,
            maximum,
            increment,
            control_options,
        )
        .expect("canonical control cell spec")
        .into_bytes();
        let append = TableDataListEntryAppend::control_cell_spec(
            u32::try_from(offset + 1).expect("small test key"),
            1,
            &payload,
        );
        let plan = prepare_table_data_list_entry_rewrite(
            &source,
            TableDataListEntryMutation::Append(append),
            list_mutation_options(&source),
        )
        .expect("mixed control append plan");
        let requirements = plan.requirements();
        let (candidate, report) = plan
            .execute(requirements.exact_limits())
            .expect("mixed control append execute");
        assert_eq!(report.output_bytes(), candidate.len());
        source = candidate;
        expected_interactions.push(interaction);
    }

    let popup_payload = crate::table::cells::pop_up_menu::canonical_cell_spec(
        41,
        false,
        crate::table::cells::pop_up_menu::DecodeOptions::for_source(&[0; 128]),
    )
    .expect("canonical popup cell spec")
    .into_bytes();
    let append = TableDataListEntryAppend::control_cell_spec(5, 1, &popup_payload);
    let plan = prepare_table_data_list_entry_rewrite(
        &source,
        TableDataListEntryMutation::Append(append),
        list_mutation_options(&source),
    )
    .expect("popup append in mixed control list");
    let requirements = plan.requirements();
    let (candidate, report) = plan
        .execute(requirements.exact_limits())
        .expect("popup append execute");
    assert_eq!(report.output_bytes(), candidate.len());
    source = candidate;

    let mut visitor = ListCollector::for_source(&source);
    let (snapshot, _) =
        decode_table_data_list_with_visitor(&source, list_mutation_options(&source), &mut visitor)
            .expect("decode mixed control list");
    assert_eq!(snapshot.list_type(), 12);
    assert_eq!(visitor.entries.len(), expected_interactions.len() + 1);
    for (entry, interaction) in visitor
        .entries
        .iter()
        .zip(expected_interactions.into_iter().chain(std::iter::once(7)))
    {
        let payload = entry.cell_spec.as_deref().expect("cell-spec payload");
        let (decoded, _) = crate::table::cells::control::decode_any_cell_spec_with_report(
            payload,
            crate::table::cells::control::DecodeOptions::for_source(payload),
        )
        .expect("neutral mixed-cell-spec dispatch");
        assert_eq!(decoded.interaction_type(), interaction);
    }
}

#[test]
fn control_payload_limit_is_preserved_through_storage_append_validation() {
    let mut source = list_minimal();
    source[1] = 12;
    let payload = valid_control_cell_spec();
    let append = TableDataListEntryAppend::control_cell_spec(12, 1, &payload);
    let options = DecodeOptions::new(
        source
            .len()
            .saturating_add(payload.len())
            .saturating_add(64),
        3,
        source
            .len()
            .saturating_add(payload.len())
            .saturating_mul(32),
        64,
        128,
        1024,
    );
    let error = prepare_table_data_list_entry_rewrite(
        &source,
        TableDataListEntryMutation::Append(append),
        options,
    )
    .expect_err("control payload must hit the shared field ceiling");
    assert_eq!(
        error.resource_limit(),
        Some(DecodeLimit::Fields {
            observed: 4,
            maximum: 3
        })
    );
}

#[test]
fn prepared_popup_list_limits_refuse_before_candidate_allocation() {
    let mut source = list_minimal();
    source[1] = 12;
    let payload = valid_control_cell_spec();
    let append = TableDataListEntryAppend::control_cell_spec(12, 1, &payload);
    let plan = prepare_table_data_list_entry_rewrite(
        &source,
        TableDataListEntryMutation::Append(append),
        list_mutation_options(&source),
    )
    .unwrap();
    let requirements = plan.requirements();
    let limits = TableDataListRewriteExecutionLimits::new(
        requirements.output_bytes() - 1,
        requirements.fields(),
        requirements.work_bytes(),
        requirements.max_depth(),
        requirements.references(),
        requirements.scratch_bytes(),
        requirements.allocations(),
    );
    let error = plan.execute(limits).unwrap_err();
    assert!(matches!(
        error.resource_limit(),
        Some(DecodeLimit::Bytes { .. })
    ));
    assert!(!source.is_empty());

    let mut format_source = list_minimal();
    // The list type is the format list for this second operation.
    format_source[1] = 2;
    let format_payload = [8, 1];
    let append = TableDataListEntryAppend::format(11, 1, &format_payload);
    let plan = prepare_table_data_list_entry_rewrite(
        &format_source,
        TableDataListEntryMutation::Append(append),
        list_mutation_options(&format_source),
    )
    .unwrap();
    let requirements = plan.requirements();
    let limits = TableDataListRewriteExecutionLimits::new(
        requirements.output_bytes(),
        requirements.fields(),
        requirements.work_bytes() - 1,
        requirements.max_depth(),
        requirements.references(),
        requirements.scratch_bytes(),
        requirements.allocations(),
    );
    let error = plan.execute(limits).unwrap_err();
    assert!(matches!(
        error.resource_limit(),
        Some(DecodeLimit::Work { .. })
    ));
}

#[test]
fn prepared_popup_list_limits_cover_fields_references_scratch_and_allocations() {
    let mut source = list_minimal();
    source[1] = 12;
    let payload = valid_control_cell_spec();
    let mut existing = Vec::new();
    v(&mut existing, 1, 1);
    v(&mut existing, 2, 1);
    b(&mut existing, 12, &payload);
    b(&mut source, 3, &existing);
    let segment = reference(700);
    b(&mut source, 4, &segment);
    let append = TableDataListEntryAppend::control_cell_spec(12, 1, &payload);
    let make_plan = || {
        prepare_table_data_list_entry_rewrite(
            &source,
            TableDataListEntryMutation::Append(append),
            list_mutation_options(&source),
        )
        .unwrap()
    };
    let requirements = make_plan().requirements();

    let error = make_plan()
        .execute(TableDataListRewriteExecutionLimits::new(
            requirements.output_bytes(),
            requirements.fields() - 1,
            requirements.work_bytes(),
            requirements.max_depth(),
            requirements.references(),
            requirements.scratch_bytes(),
            requirements.allocations(),
        ))
        .unwrap_err();
    assert!(matches!(
        error.resource_limit(),
        Some(DecodeLimit::Fields { .. })
    ));

    let error = make_plan()
        .execute(TableDataListRewriteExecutionLimits::new(
            requirements.output_bytes(),
            requirements.fields(),
            requirements.work_bytes(),
            requirements.max_depth(),
            requirements.references() - 1,
            requirements.scratch_bytes(),
            requirements.allocations(),
        ))
        .unwrap_err();
    assert!(matches!(
        error.resource_limit(),
        Some(DecodeLimit::References { .. })
    ));

    let error = make_plan()
        .execute(TableDataListRewriteExecutionLimits::new(
            requirements.output_bytes(),
            requirements.fields(),
            requirements.work_bytes(),
            requirements.max_depth(),
            requirements.references(),
            requirements.scratch_bytes() - 1,
            requirements.allocations(),
        ))
        .unwrap_err();
    assert!(matches!(
        error.resource_limit(),
        Some(DecodeLimit::Allocation { .. })
    ));

    let error = make_plan()
        .execute(TableDataListRewriteExecutionLimits::new(
            requirements.output_bytes(),
            requirements.fields(),
            requirements.work_bytes(),
            requirements.max_depth(),
            requirements.references(),
            requirements.scratch_bytes(),
            requirements.allocations() - 1,
        ))
        .unwrap_err();
    assert!(matches!(
        error.resource_limit(),
        Some(DecodeLimit::Allocation { .. })
    ));

    let error = make_plan()
        .execute(
            TableDataListRewriteExecutionLimits::new(
                requirements.output_bytes(),
                requirements.fields(),
                requirements.work_bytes(),
                requirements.max_depth(),
                requirements.references(),
                requirements.scratch_bytes(),
                requirements.allocations(),
            )
            .with_retained_bytes(requirements.retained_bytes() - 1),
        )
        .unwrap_err();
    assert!(matches!(
        error.resource_limit(),
        Some(DecodeLimit::Retained { .. })
    ));
}

#[test]
fn prepared_control_cell_spec_reference_rejects_deprecated_fields() {
    let mut source = minimal_store();
    let mut deprecated = reference(7);
    v(&mut deprecated, 2, 1);
    b(&mut source, 21, &deprecated);
    let error = prepare_data_store_control_cell_spec_table_rewrite(
        &source,
        ControlCellSpecTableReferenceEdit::replace(7, 8),
        options(&source),
    )
    .unwrap_err();
    assert_eq!(error.resource_limit(), None);
}

#[test]
fn prepared_comment_storage_reference_rewrites_data_store_and_nested_model() {
    let source = minimal_store();
    let rewrite_options = DecodeOptions::new(
        source.len().saturating_add(64),
        1_000_000,
        source.len().saturating_add(64).saturating_mul(20),
        64,
        20_000,
        1_000_000,
    );
    let plan = prepare_data_store_comment_storage_table_rewrite(
        &source,
        ControlCellSpecTableReferenceEdit::insert(41),
        rewrite_options,
    )
    .expect("comment-storage DataStore plan");
    let requirements = plan.requirements();
    let (candidate, report) = plan
        .execute(requirements.exact_limits())
        .expect("comment-storage DataStore execute");
    let (snapshot, _) = decode_data_store_with_report(&candidate, options(&candidate))
        .expect("comment-storage DataStore readback");
    assert_eq!(
        snapshot
            .comment_storage_table()
            .map(ReferenceSnapshot::identifier),
        Some(41)
    );
    assert_eq!(snapshot.control_cell_spec_table(), None);
    assert_eq!(report.output_bytes(), candidate.len());

    let replaced = rewrite_data_store_comment_storage_table(
        &candidate,
        ControlCellSpecTableReferenceEdit::replace(41, 42),
        DecodeOptions::new(
            candidate.len().saturating_add(64),
            1_000_000,
            candidate.len().saturating_add(64).saturating_mul(20),
            64,
            20_000,
            1_000_000,
        ),
    )
    .expect("comment-storage DataStore replacement")
    .0;
    assert_eq!(
        decode_data_store_with_report(&replaced, options(&replaced))
            .expect("replacement readback")
            .0
            .comment_storage_table()
            .map(ReferenceSnapshot::identifier),
        Some(42)
    );
    assert!(
        prepare_data_store_comment_storage_table_rewrite(
            &candidate,
            ControlCellSpecTableReferenceEdit::replace(99, 42),
            DecodeOptions::new(
                candidate.len().saturating_add(64),
                1_000_000,
                candidate.len().saturating_add(64).saturating_mul(20),
                64,
                20_000,
                1_000_000,
            ),
        )
        .is_err()
    );

    let model = strict_model(Some(b"Table"));
    let model_rewrite_options = DecodeOptions::new(
        model.len().saturating_add(64),
        1_000_000,
        model.len().saturating_add(64).saturating_mul(32),
        64,
        20_000,
        1_000_000,
    );
    let plan = prepare_table_model_comment_storage_table_rewrite(
        &model,
        ControlCellSpecTableReferenceEdit::insert(51),
        model_rewrite_options,
    )
    .expect("comment-storage model plan");
    let requirements = plan.requirements();
    let (candidate, report) = plan
        .execute(requirements.exact_limits())
        .expect("comment-storage model execute");
    let (model_snapshot, _) =
        decode_table_model_with_report(&candidate, options(&candidate)).unwrap();
    let (store_snapshot, _) = decode_data_store_with_report(
        model_snapshot.base_data_store(),
        options(model_snapshot.base_data_store()),
    )
    .unwrap();
    assert_eq!(
        store_snapshot
            .comment_storage_table()
            .map(ReferenceSnapshot::identifier),
        Some(51)
    );
    assert_eq!(report.output_bytes(), candidate.len());
}
