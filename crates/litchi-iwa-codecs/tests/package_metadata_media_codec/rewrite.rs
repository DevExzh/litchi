use super::*;

fn rewrite_options(source: &[u8]) -> DecodeOptions {
    let baseline = options(source);
    DecodeOptions::new(
        baseline.max_message_bytes(),
        baseline.max_fields(),
        source.len().saturating_mul(64).max(1),
        baseline.max_components(),
        baseline.max_data_records(),
        baseline.max_owners(),
        baseline.max_digest_bytes(),
        baseline.max_name_bytes(),
        baseline.max_depth(),
    )
    .with_max_output_bytes(source.len().saturating_mul(4).max(1))
}

fn inspect_facts(source: &[u8]) -> Facts {
    let mut facts = Facts::default();
    visit_package_metadata_media(source, options(source), &mut facts)
        .expect("rewriter output should remain inspectable");
    facts
}

#[test]
fn data_info_addition_is_canonical_and_exact_removal_is_its_inverse() {
    let source = canonical_source();
    let new_digest = digest(0x44);
    let additions = [DataInfoAddition::new(50, &new_digest, "middle.m4a")
        .with_file_name("middle.m4a")
        .with_materialized_length(7_654)];
    let batch = MediaRewriteBatch::new(&additions, &[], &[], &[]);

    let output = rewrite_package_metadata_media(&source, batch, rewrite_options(&source)).unwrap();
    let report = output.report();
    assert_eq!(report.input_bytes(), source.len());
    assert_eq!(report.data_additions(), 1);
    assert_eq!(report.data_removals(), 0);
    assert_eq!(report.owner_additions(), 0);
    assert_eq!(report.owner_removals(), 0);
    assert_eq!(report.output_bytes(), output.bytes().len());
    assert!(output.bytes().starts_with(&source));

    let added = output.into_bytes();
    let facts = inspect_facts(&added);
    assert_eq!(facts.data_infos.len(), 3);
    assert_eq!(facts.data_infos[2].0, 50);
    assert_eq!(facts.data_infos[2].1, new_digest);
    assert_eq!(facts.data_infos[2].2, "middle.m4a");
    assert_eq!(facts.data_infos[2].3.as_deref(), Some("middle.m4a"));
    assert_eq!(facts.data_infos[2].4, Some(7_654));

    let removals = [DataInfoRemoval::new(50)];
    let inverse = MediaRewriteBatch::new(&[], &removals, &[], &[]);
    let restored =
        rewrite_package_metadata_media(&added, inverse, rewrite_options(&added)).unwrap();
    assert_eq!(restored.bytes(), source);
}

#[test]
fn owner_addition_inserts_a_distinct_owner_and_exact_removal_drops_it() {
    let source = canonical_source();
    let selector = ComponentSelector::new(7, "Index/Document.iwa");
    let additions = [DataReferenceOwnerAddition::new(selector, 41, 94, 3)];
    let batch = MediaRewriteBatch::new(&[], &[], &additions, &[]);

    let output = rewrite_package_metadata_media(&source, batch, rewrite_options(&source)).unwrap();
    let report = output.report();
    assert_eq!(report.owner_additions(), 1);
    let added = output.into_bytes();
    let facts = inspect_facts(&added);
    assert_eq!(facts.references, [(7, 41, 3, false), (7, 42, 1, false)]);
    assert_eq!(facts.owners.len(), 4);
    assert_eq!(facts.owners[2], (7, 41, 3, false));

    let removals = [DataReferenceOwnerRemoval::new(selector, 41, 94, 3)];
    let inverse = MediaRewriteBatch::new(&[], &[], &[], &removals);
    let restored =
        rewrite_package_metadata_media(&added, inverse, rewrite_options(&added)).unwrap();
    assert_eq!(restored.bytes(), source);
}

#[test]
fn owner_addition_creates_a_missing_parent_and_last_owner_removal_drops_parent() {
    let source = canonical_source();
    let selector = ComponentSelector::new(8, "Index/Metadata.iwa");
    let additions = [DataReferenceOwnerAddition::new(selector, 42, 99, 1)];
    let batch = MediaRewriteBatch::new(&[], &[], &additions, &[]);
    let output = rewrite_package_metadata_media(&source, batch, rewrite_options(&source)).unwrap();
    let added = output.into_bytes();
    let facts = inspect_facts(&added);
    assert!(facts.references.contains(&(8, 42, 1, false)));
    assert!(facts.owners.contains(&(8, 42, 1, false)));

    let removals = [DataReferenceOwnerRemoval::new(selector, 42, 99, 1)];
    let inverse = MediaRewriteBatch::new(&[], &[], &[], &removals);
    let removed = rewrite_package_metadata_media(&added, inverse, rewrite_options(&added)).unwrap();
    let facts = inspect_facts(removed.bytes());
    assert!(!facts.references.contains(&(8, 42, 0, false)));
    assert!(!facts.owners.contains(&(8, 42, 1, false)));
}

#[test]
fn owner_count_update_is_exact_and_byte_preserving_with_an_exact_inverse() {
    let source = canonical_source();
    let selector = ComponentSelector::new(7, "Index/Document.iwa");
    let updates = [DataReferenceOwnerCountUpdate::new(selector, 41, 92, 2, 4)];
    let batch = MediaRewriteBatch::new(&[], &[], &[], &[]).with_owner_updates(&updates);

    let output = rewrite_package_metadata_media(&source, batch, rewrite_options(&source)).unwrap();
    assert_eq!(output.report().owner_additions(), 0);
    assert_eq!(output.report().owner_removals(), 0);
    assert_eq!(output.report().owner_updates(), 1);
    let updated = output.into_bytes();
    let facts = inspect_facts(&updated);
    assert_eq!(
        facts.owners,
        [(7, 41, 1, false), (7, 41, 4, false), (7, 42, 1, false)]
    );

    let inverse_updates = [DataReferenceOwnerCountUpdate::new(selector, 41, 92, 4, 2)];
    let inverse =
        MediaRewriteBatch::new(&[], &[], &[], &[]).with_owner_count_updates(&inverse_updates);
    let restored =
        rewrite_package_metadata_media(&updated, inverse, rewrite_options(&updated)).unwrap();
    assert_eq!(restored.bytes(), source);
}

#[test]
fn owner_count_update_rejects_stale_zero_duplicate_conflicting_and_opaque_requests() {
    let source = canonical_source();
    let selector = ComponentSelector::new(7, "Index/Document.iwa");

    let zero_expected = [DataReferenceOwnerCountUpdate::new(selector, 41, 91, 0, 2)];
    let error = rewrite_package_metadata_media(
        &source,
        MediaRewriteBatch::new(&[], &[], &[], &[]).with_owner_updates(&zero_expected),
        rewrite_options(&source),
    )
    .unwrap_err();
    assert_eq!(
        error.invalid_reason(),
        Some(InvalidReason::InvalidIdentifier)
    );

    let zero_new = [DataReferenceOwnerCountUpdate::new(selector, 41, 91, 1, 0)];
    let error = rewrite_package_metadata_media(
        &source,
        MediaRewriteBatch::new(&[], &[], &[], &[]).with_owner_updates(&zero_new),
        rewrite_options(&source),
    )
    .unwrap_err();
    assert_eq!(
        error.invalid_reason(),
        Some(InvalidReason::InvalidIdentifier)
    );

    let stale = [DataReferenceOwnerCountUpdate::new(selector, 41, 91, 9, 2)];
    let error = rewrite_package_metadata_media(
        &source,
        MediaRewriteBatch::new(&[], &[], &[], &[]).with_owner_updates(&stale),
        rewrite_options(&source),
    )
    .unwrap_err();
    assert_eq!(
        error.invalid_reason(),
        Some(InvalidReason::ExistingOwnerCollision)
    );

    let duplicate = [
        DataReferenceOwnerCountUpdate::new(selector, 41, 91, 1, 2),
        DataReferenceOwnerCountUpdate::new(selector, 41, 91, 1, 3),
    ];
    let error = rewrite_package_metadata_media(
        &source,
        MediaRewriteBatch::new(&[], &[], &[], &[]).with_owner_updates(&duplicate),
        rewrite_options(&source),
    )
    .unwrap_err();
    assert_eq!(
        error.invalid_reason(),
        Some(InvalidReason::ConflictingOperation)
    );

    let additions = [DataReferenceOwnerAddition::new(selector, 41, 91, 1)];
    let conflicts_with_addition = [DataReferenceOwnerCountUpdate::new(selector, 41, 91, 1, 2)];
    let error = rewrite_package_metadata_media(
        &source,
        MediaRewriteBatch::new(&[], &[], &additions, &[])
            .with_owner_updates(&conflicts_with_addition),
        rewrite_options(&source),
    )
    .unwrap_err();
    assert_eq!(
        error.invalid_reason(),
        Some(InvalidReason::DuplicateOperation)
    );

    let removals = [DataReferenceOwnerRemoval::new(selector, 41, 91, 1)];
    let conflicts_with_removal = [DataReferenceOwnerCountUpdate::new(selector, 41, 91, 1, 2)];
    let error = rewrite_package_metadata_media(
        &source,
        MediaRewriteBatch::new(&[], &[], &[], &removals)
            .with_owner_updates(&conflicts_with_removal),
        rewrite_options(&source),
    )
    .unwrap_err();
    assert_eq!(
        error.invalid_reason(),
        Some(InvalidReason::DuplicateOperation)
    );

    let opaque = source_with_unknowns();
    let opaque_updates = [DataReferenceOwnerCountUpdate::new(selector, 41, 91, 1, 2)];
    let error = rewrite_package_metadata_media(
        &opaque,
        MediaRewriteBatch::new(&[], &[], &[], &[]).with_owner_updates(&opaque_updates),
        rewrite_options(&opaque),
    )
    .unwrap_err();
    assert_eq!(
        error.invalid_reason(),
        Some(InvalidReason::UnknownSelectedRecord)
    );
}

#[test]
fn untouched_unknown_records_are_byte_preserved_while_selected_unknowns_refuse_mutation() {
    let source = source_with_unknowns();
    let new_digest = digest(0xa0);
    let additions = [DataInfoAddition::new(50, &new_digest, "new.m4a")];
    let add_batch = MediaRewriteBatch::new(&additions, &[], &[], &[]);
    let output =
        rewrite_package_metadata_media(&source, add_batch, rewrite_options(&source)).unwrap();
    assert!(output.bytes().starts_with(&source));
    assert!(inspect_facts(output.bytes()).data_infos[0].5);

    let selector = ComponentSelector::new(7, "Index/Document.iwa");
    let owner_additions = [DataReferenceOwnerAddition::new(selector, 41, 94, 1)];
    let error = rewrite_package_metadata_media(
        &source,
        MediaRewriteBatch::new(&[], &[], &owner_additions, &[]),
        rewrite_options(&source),
    )
    .unwrap_err();
    assert_eq!(
        error.invalid_reason(),
        Some(InvalidReason::UnknownSelectedRecord)
    );

    let removals = [DataInfoRemoval::new(41)];
    let error = rewrite_package_metadata_media(
        &source,
        MediaRewriteBatch::new(&[], &removals, &[], &[]),
        rewrite_options(&source),
    )
    .unwrap_err();
    assert_eq!(
        error.invalid_reason(),
        Some(InvalidReason::UnknownSelectedRecord)
    );

    let owner_removals = [DataReferenceOwnerRemoval::new(selector, 41, 91, 1)];
    let error = rewrite_package_metadata_media(
        &source,
        MediaRewriteBatch::new(&[], &[], &[], &owner_removals),
        rewrite_options(&source),
    )
    .unwrap_err();
    assert_eq!(
        error.invalid_reason(),
        Some(InvalidReason::UnknownSelectedRecord)
    );
}

#[test]
fn rewrite_rejects_duplicate_operations_collisions_and_reference_violations_atomically() {
    let source = canonical_source();
    let source_before = source.clone();
    let first_digest = digest(0x31);
    let additions = [
        DataInfoAddition::new(50, &first_digest, "one.m4a"),
        DataInfoAddition::new(50, &first_digest, "two.m4a"),
    ];
    let error = rewrite_package_metadata_media(
        &source,
        MediaRewriteBatch::new(&additions, &[], &[], &[]),
        rewrite_options(&source),
    )
    .unwrap_err();
    assert_eq!(
        error.invalid_reason(),
        Some(InvalidReason::DuplicateOperation)
    );
    assert_eq!(source, source_before);

    let collision = [DataInfoAddition::new(41, &first_digest, "collision.m4a")];
    let error = rewrite_package_metadata_media(
        &source,
        MediaRewriteBatch::new(&collision, &[], &[], &[]),
        rewrite_options(&source),
    )
    .unwrap_err();
    assert_eq!(
        error.invalid_reason(),
        Some(InvalidReason::ExistingDataCollision)
    );

    let referenced = [DataInfoRemoval::new(41)];
    let error = rewrite_package_metadata_media(
        &source,
        MediaRewriteBatch::new(&[], &referenced, &[], &[]),
        rewrite_options(&source),
    )
    .unwrap_err();
    assert_eq!(
        error.invalid_reason(),
        Some(InvalidReason::DataInfoReferenced)
    );

    let selector = ComponentSelector::new(7, "Index/Document.iwa");
    let existing_owner = [DataReferenceOwnerAddition::new(selector, 41, 91, 1)];
    let error = rewrite_package_metadata_media(
        &source,
        MediaRewriteBatch::new(&[], &[], &existing_owner, &[]),
        rewrite_options(&source),
    )
    .unwrap_err();
    assert_eq!(
        error.invalid_reason(),
        Some(InvalidReason::ExistingOwnerCollision)
    );

    let mismatched = [DataReferenceOwnerRemoval::new(selector, 41, 91, 7)];
    let error = rewrite_package_metadata_media(
        &source,
        MediaRewriteBatch::new(&[], &[], &[], &mismatched),
        rewrite_options(&source),
    )
    .unwrap_err();
    assert_eq!(
        error.invalid_reason(),
        Some(InvalidReason::ExistingOwnerCollision)
    );

    let missing_component = [DataReferenceOwnerRemoval::new(
        ComponentSelector::new(77, "Index/Missing.iwa"),
        41,
        91,
        1,
    )];
    let error = rewrite_package_metadata_media(
        &source,
        MediaRewriteBatch::new(&[], &[], &[], &missing_component),
        rewrite_options(&source),
    )
    .unwrap_err();
    assert_eq!(
        error.invalid_reason(),
        Some(InvalidReason::ComponentNotFound)
    );

    let missing_data = [DataReferenceOwnerAddition::new(selector, 999, 94, 1)];
    let error = rewrite_package_metadata_media(
        &source,
        MediaRewriteBatch::new(&[], &[], &missing_data, &[]),
        rewrite_options(&source),
    )
    .unwrap_err();
    assert_eq!(
        error.invalid_reason(),
        Some(InvalidReason::DataInfoNotFound)
    );
}

#[test]
fn malformed_additions_and_source_duplicates_fail_closed_before_publication() {
    let source = canonical_source();
    let invalid_digest_value = digest(0x31);
    let invalid_id = [DataInfoAddition::new(0, &invalid_digest_value, "new.m4a")];
    let error = rewrite_package_metadata_media(
        &source,
        MediaRewriteBatch::new(&invalid_id, &[], &[], &[]),
        rewrite_options(&source),
    )
    .unwrap_err();
    assert_eq!(
        error.invalid_reason(),
        Some(InvalidReason::InvalidIdentifier)
    );

    let invalid_digest = [DataInfoAddition::new(50, &[1, 2], "new.m4a")];
    let error = rewrite_package_metadata_media(
        &source,
        MediaRewriteBatch::new(&invalid_digest, &[], &[], &[]),
        rewrite_options(&source),
    )
    .unwrap_err();
    assert_eq!(error.invalid_reason(), Some(InvalidReason::InvalidDigest));

    let invalid_path = [DataInfoAddition::new(
        50,
        &invalid_digest_value,
        "../new.m4a",
    )];
    let error = rewrite_package_metadata_media(
        &source,
        MediaRewriteBatch::new(&invalid_path, &[], &[], &[]),
        rewrite_options(&source),
    )
    .unwrap_err();
    assert_eq!(error.invalid_reason(), Some(InvalidReason::InvalidName));

    let zero_count = [DataReferenceOwnerAddition::new(
        ComponentSelector::new(7, "Index/Document.iwa"),
        41,
        95,
        0,
    )];
    let error = rewrite_package_metadata_media(
        &source,
        MediaRewriteBatch::new(&[], &[], &zero_count, &[]),
        rewrite_options(&source),
    )
    .unwrap_err();
    assert_eq!(
        error.invalid_reason(),
        Some(InvalidReason::InvalidIdentifier)
    );

    let mut duplicate = canonical_source();
    let duplicate_record = data_info(41, &digest(0x10), "intro.m4a", None, None, false);
    field_bytes(&mut duplicate, 4, &duplicate_record);
    let error = rewrite_package_metadata_media(
        &duplicate,
        MediaRewriteBatch::empty(),
        rewrite_options(&duplicate),
    )
    .unwrap_err();
    assert_eq!(
        error.invalid_reason(),
        Some(InvalidReason::DuplicateDataInfo)
    );
}

#[test]
fn prepare_execute_charges_exact_resources_and_refuses_tight_limits_without_output() {
    let source = canonical_source();
    let new_digest = digest(0xd0);
    let additions = [DataInfoAddition::new(50, &new_digest, "new.m4a")];
    let batch = MediaRewriteBatch::new(&additions, &[], &[], &[]);
    let prepared = prepare_package_metadata_media_rewrite(&source, batch, rewrite_options(&source))
        .expect("valid rewrite should prepare");
    let requirements = prepared.execution_requirements();
    assert_eq!(prepared.output_size(), requirements.output_bytes());
    assert!(requirements.output_bytes() > source.len());
    assert!(requirements.fields() > 0);
    assert!(requirements.work_bytes() > 0);
    assert_eq!(requirements.allocations(), 1);
    assert_eq!(requirements.retained_bytes(), requirements.output_bytes());
    assert_eq!(requirements.scratch_bytes(), 0);

    let exact = requirements.exact_limits();
    let output = prepared
        .execute(exact)
        .expect("exact limits should execute");
    assert_eq!(output.bytes().len(), requirements.output_bytes());
    assert_eq!(output.report().allocations(), 1);

    let prepared = prepare_package_metadata_media_rewrite(&source, batch, rewrite_options(&source))
        .expect("valid rewrite should prepare again");
    let mut too_small = exact;
    too_small.max_output_bytes = requirements.output_bytes().saturating_sub(1);
    let error = prepared.execute(too_small).unwrap_err();
    assert!(matches!(
        error.resource_limit(),
        Some(DecodeLimit::OutputBytes { .. })
    ));

    let prepared = prepare_package_metadata_media_rewrite(&source, batch, rewrite_options(&source))
        .expect("valid rewrite should prepare again");
    let mut too_few_fields = exact;
    too_few_fields.max_fields = requirements.fields().saturating_sub(1);
    let error = prepared.execute(too_few_fields).unwrap_err();
    assert!(matches!(
        error.resource_limit(),
        Some(DecodeLimit::Fields { .. })
    ));

    let prepared = prepare_package_metadata_media_rewrite(&source, batch, rewrite_options(&source))
        .expect("valid rewrite should prepare again");
    let mut too_little_work = exact;
    too_little_work.max_work_bytes = requirements.work_bytes().saturating_sub(1);
    let error = prepared.execute(too_little_work).unwrap_err();
    assert!(matches!(
        error.resource_limit(),
        Some(DecodeLimit::Work { .. })
    ));

    let mut output_limited_options = rewrite_options(&source);
    output_limited_options = output_limited_options.with_max_output_bytes(source.len());
    let error = prepare_package_metadata_media_rewrite(&source, batch, output_limited_options)
        .expect_err("output limit should refuse preparation");
    assert!(matches!(
        error.resource_limit(),
        Some(DecodeLimit::OutputBytes { .. })
    ));
}

#[test]
fn execution_allocation_and_retention_limits_fail_before_candidate_allocation() {
    let source = canonical_source();
    let digest = digest(0xe0);
    let additions = [DataInfoAddition::new(50, &digest, "new.m4a")];
    let batch = MediaRewriteBatch::new(&additions, &[], &[], &[]);
    let prepared = prepare_package_metadata_media_rewrite(&source, batch, rewrite_options(&source))
        .expect("valid rewrite should prepare");
    let requirements = prepared.execution_requirements();
    let mut no_allocations = requirements.exact_limits();
    no_allocations.max_allocations = 0;
    let error = prepared.execute(no_allocations).unwrap_err();
    assert_eq!(error.invalid_reason(), Some(InvalidReason::Verification));

    let prepared = prepare_package_metadata_media_rewrite(&source, batch, rewrite_options(&source))
        .expect("valid rewrite should prepare again");
    let mut no_retention = requirements.exact_limits();
    no_retention.max_retained_bytes = requirements.retained_bytes().saturating_sub(1);
    let error = prepared.execute(no_retention).unwrap_err();
    assert_eq!(error.invalid_reason(), Some(InvalidReason::Verification));
}
