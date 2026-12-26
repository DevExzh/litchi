use super::*;

#[test]
fn canonical_inspection_streams_borrowed_data_and_owner_facts() {
    let source = canonical_source();
    let mut facts = Facts::default();
    let report = visit_package_metadata_media(&source, options(&source), &mut facts).unwrap();

    assert_eq!(report.input_bytes(), source.len());
    assert_eq!(report.components(), 2);
    assert_eq!(report.data_records(), 2);
    assert_eq!(report.owners(), 3);
    assert_eq!(report.unknown_records(), 0);
    assert!(!report.data_metadata_map_present());
    assert_eq!(facts.components[0].0, 7);
    assert_eq!(facts.components[0].1, "Index/Document.iwa");
    assert_eq!(facts.components[0].2, None);
    assert_eq!(facts.components[1].2.as_deref(), Some("Index/Metadata.iwa"));
    assert_eq!(facts.references, [(7, 41, 2, false), (7, 42, 1, false)]);
    assert_eq!(
        facts.owners,
        [(7, 41, 1, false), (7, 41, 2, false), (7, 42, 1, false)]
    );
    assert_eq!(facts.data_infos[0].0, 41);
    assert_eq!(facts.data_infos[0].1, digest(0x10));
    assert_eq!(facts.data_infos[0].2, "intro.m4a");
    assert_eq!(facts.data_infos[0].3.as_deref(), Some("intro.m4a"));
    assert_eq!(facts.data_infos[0].4, Some(4_096));
}

#[test]
fn inspection_preserves_unknown_facts_without_materializing_them() {
    let source = source_with_unknowns();
    let mut facts = Facts::default();
    let report = visit_package_metadata_media(&source, options(&source), &mut facts).unwrap();

    assert!(report.unknown_records() >= 4);
    assert!(facts.components[0].3);
    assert!(facts.references[0].3);
    assert!(facts.owners[0].3);
    assert!(facts.data_infos[0].5);
}

#[test]
fn empty_batch_inspection_is_exact_and_does_not_allocate_output() {
    let source = canonical_source();
    let report = inspect_package_metadata_media(&source, options(&source)).unwrap();
    assert_eq!(report.input_bytes(), source.len());
    assert_eq!(report.data_records(), 2);
    assert!(MediaRewriteBatch::empty().is_empty());
}

#[test]
fn duplicate_data_info_and_component_and_owner_records_are_rejected() {
    let first_digest = digest(0x10);
    let first = data_info(41, &first_digest, "intro.m4a", None, None, false);
    let duplicate_data = package(200, &[], &[first.clone(), first], false);
    let error =
        inspect_package_metadata_media(&duplicate_data, options(&duplicate_data)).unwrap_err();
    assert_eq!(
        error.invalid_reason(),
        Some(InvalidReason::DuplicateDataInfo)
    );

    let duplicate_component = package(
        200,
        &[
            component(7, "Index/Document.iwa", None, &[], false),
            component(7, "Index/Document.iwa", None, &[], false),
        ],
        &[],
        false,
    );
    let error = inspect_package_metadata_media(&duplicate_component, options(&duplicate_component))
        .unwrap_err();
    assert_eq!(
        error.invalid_reason(),
        Some(InvalidReason::DuplicateComponent)
    );

    let duplicate_owner = [(91, 1), (91, 2)];
    let duplicate_owner_source = package(
        200,
        &[component(
            7,
            "Index/Document.iwa",
            None,
            &[(41, &duplicate_owner, false)],
            false,
        )],
        &[data_info(41, &first_digest, "intro.m4a", None, None, false)],
        false,
    );
    let error =
        inspect_package_metadata_media(&duplicate_owner_source, options(&duplicate_owner_source))
            .unwrap_err();
    assert_eq!(error.invalid_reason(), Some(InvalidReason::DuplicateOwner));
}

#[test]
fn malformed_required_identifiers_digest_names_and_counts_fail_closed() {
    let malformed_cases = [
        (
            package(
                200,
                &[],
                &[data_info(0, &digest(0x10), "intro.m4a", None, None, false)],
                false,
            ),
            InvalidReason::InvalidIdentifier,
        ),
        (
            package(
                200,
                &[],
                &[data_info(41, &[1, 2], "intro.m4a", None, None, false)],
                false,
            ),
            InvalidReason::InvalidDigest,
        ),
        (
            package(
                200,
                &[],
                &[data_info(
                    41,
                    &digest(0x10),
                    "../intro.m4a",
                    None,
                    None,
                    false,
                )],
                false,
            ),
            InvalidReason::InvalidName,
        ),
        (
            package(
                200,
                &[component(
                    7,
                    "Index/Document.iwa",
                    None,
                    &[(41, &[(91, 0)], false)],
                    false,
                )],
                &[data_info(41, &digest(0x10), "intro.m4a", None, None, false)],
                false,
            ),
            InvalidReason::InvalidIdentifier,
        ),
    ];

    for (source, expected) in malformed_cases {
        let error = inspect_package_metadata_media(&source, options(&source)).unwrap_err();
        assert_eq!(error.invalid_reason(), Some(expected));
    }

    let empty_name = package(
        200,
        &[],
        &[data_info(41, &digest(0x10), "", None, None, false)],
        false,
    );
    let error = inspect_package_metadata_media(&empty_name, options(&empty_name)).unwrap_err();
    assert_eq!(error.invalid_reason(), Some(InvalidReason::InvalidName));
}

#[test]
fn missing_required_fields_and_malformed_wire_fail_before_callbacks() {
    let mut missing_data_identifier = Vec::new();
    field_bytes(&mut missing_data_identifier, 2, &digest(0x10));
    field_bytes(&mut missing_data_identifier, 3, b"intro.m4a");
    let source = package(200, &[], &[missing_data_identifier], false);
    let mut facts = Facts::default();
    let error = visit_package_metadata_media(&source, options(&source), &mut facts).unwrap_err();
    assert_eq!(
        error.invalid_reason(),
        Some(InvalidReason::MissingRequiredField)
    );
    assert!(facts.data_infos.is_empty());

    let mut malformed = canonical_source();
    malformed[0] = 0x09;
    let error = inspect_package_metadata_media(&malformed, options(&malformed)).unwrap_err();
    assert_eq!(error.invalid_reason(), Some(InvalidReason::MalformedWire));
}

#[test]
fn every_structural_limit_is_reported_as_a_typed_refusal() {
    let source = canonical_source();
    let baseline = options(&source);
    let cases = [
        (
            DecodeOptions::new(
                source.len() - 1,
                baseline.max_fields(),
                baseline.max_work_bytes(),
                baseline.max_components(),
                baseline.max_data_records(),
                baseline.max_owners(),
                baseline.max_digest_bytes(),
                baseline.max_name_bytes(),
                baseline.max_depth(),
            ),
            DecodeLimit::Bytes {
                observed: source.len(),
                maximum: source.len() - 1,
            },
        ),
        (
            DecodeOptions::new(
                baseline.max_message_bytes(),
                1,
                baseline.max_work_bytes(),
                baseline.max_components(),
                baseline.max_data_records(),
                baseline.max_owners(),
                baseline.max_digest_bytes(),
                baseline.max_name_bytes(),
                baseline.max_depth(),
            ),
            DecodeLimit::Fields {
                observed: 0,
                maximum: 1,
            },
        ),
        (
            DecodeOptions::new(
                baseline.max_message_bytes(),
                baseline.max_fields(),
                1,
                baseline.max_components(),
                baseline.max_data_records(),
                baseline.max_owners(),
                baseline.max_digest_bytes(),
                baseline.max_name_bytes(),
                baseline.max_depth(),
            ),
            DecodeLimit::Work {
                observed: 0,
                maximum: 1,
            },
        ),
        (
            DecodeOptions::new(
                baseline.max_message_bytes(),
                baseline.max_fields(),
                baseline.max_work_bytes(),
                1,
                baseline.max_data_records(),
                baseline.max_owners(),
                baseline.max_digest_bytes(),
                baseline.max_name_bytes(),
                baseline.max_depth(),
            ),
            DecodeLimit::Components {
                observed: 0,
                maximum: 1,
            },
        ),
        (
            DecodeOptions::new(
                baseline.max_message_bytes(),
                baseline.max_fields(),
                baseline.max_work_bytes(),
                baseline.max_components(),
                1,
                baseline.max_owners(),
                baseline.max_digest_bytes(),
                baseline.max_name_bytes(),
                baseline.max_depth(),
            ),
            DecodeLimit::DataRecords {
                observed: 0,
                maximum: 1,
            },
        ),
        (
            DecodeOptions::new(
                baseline.max_message_bytes(),
                baseline.max_fields(),
                baseline.max_work_bytes(),
                baseline.max_components(),
                baseline.max_data_records(),
                2,
                baseline.max_digest_bytes(),
                baseline.max_name_bytes(),
                baseline.max_depth(),
            ),
            DecodeLimit::Owners {
                observed: 0,
                maximum: 2,
            },
        ),
        (
            DecodeOptions::new(
                baseline.max_message_bytes(),
                baseline.max_fields(),
                baseline.max_work_bytes(),
                baseline.max_components(),
                baseline.max_data_records(),
                baseline.max_owners(),
                19,
                baseline.max_name_bytes(),
                baseline.max_depth(),
            ),
            DecodeLimit::DigestBytes {
                observed: 0,
                maximum: 19,
            },
        ),
        (
            DecodeOptions::new(
                baseline.max_message_bytes(),
                baseline.max_fields(),
                baseline.max_work_bytes(),
                baseline.max_components(),
                baseline.max_data_records(),
                baseline.max_owners(),
                baseline.max_digest_bytes(),
                3,
                baseline.max_depth(),
            ),
            DecodeLimit::NameBytes {
                observed: 0,
                maximum: 3,
            },
        ),
        (
            DecodeOptions::new(
                baseline.max_message_bytes(),
                baseline.max_fields(),
                baseline.max_work_bytes(),
                baseline.max_components(),
                baseline.max_data_records(),
                baseline.max_owners(),
                baseline.max_digest_bytes(),
                baseline.max_name_bytes(),
                1,
            ),
            DecodeLimit::Nesting {
                observed: 0,
                maximum: 1,
            },
        ),
    ];

    for (limited, expected) in cases {
        let error = inspect_package_metadata_media(&source, limited).unwrap_err();
        let actual = error.resource_limit().expect("limit should be reported");
        assert_eq!(
            core::mem::discriminant(&actual),
            core::mem::discriminant(&expected)
        );
        match (actual, expected) {
            (
                DecodeLimit::Bytes { maximum: left, .. },
                DecodeLimit::Bytes { maximum: right, .. },
            )
            | (
                DecodeLimit::Fields { maximum: left, .. },
                DecodeLimit::Fields { maximum: right, .. },
            )
            | (DecodeLimit::Work { maximum: left, .. }, DecodeLimit::Work { maximum: right, .. })
            | (
                DecodeLimit::Components { maximum: left, .. },
                DecodeLimit::Components { maximum: right, .. },
            )
            | (
                DecodeLimit::DataRecords { maximum: left, .. },
                DecodeLimit::DataRecords { maximum: right, .. },
            )
            | (
                DecodeLimit::Owners { maximum: left, .. },
                DecodeLimit::Owners { maximum: right, .. },
            )
            | (
                DecodeLimit::DigestBytes { maximum: left, .. },
                DecodeLimit::DigestBytes { maximum: right, .. },
            )
            | (
                DecodeLimit::NameBytes { maximum: left, .. },
                DecodeLimit::NameBytes { maximum: right, .. },
            ) => assert_eq!(left, right),
            (
                DecodeLimit::Nesting { maximum: left, .. },
                DecodeLimit::Nesting { maximum: right, .. },
            ) => assert_eq!(left, right),
            _ => unreachable!("discriminants were checked above"),
        }
    }
}

#[test]
fn selectors_are_borrowed_and_constructor_values_are_strictly_typed() {
    let selector = ComponentSelector::new(7, "Index/Document.iwa");
    assert_eq!(selector.identifier(), 7);
    assert_eq!(selector.locator(), "Index/Document.iwa");

    let digest = digest(0x33);
    let addition = DataInfoAddition::new(50, &digest, "new.m4a")
        .with_file_name("new.m4a")
        .with_materialized_length(5);
    assert_eq!(addition.identifier(), 50);
    assert_eq!(addition.digest(), digest);
    assert_eq!(addition.preferred_file_name(), "new.m4a");
    assert_eq!(addition.file_name(), Some("new.m4a"));
    assert_eq!(addition.materialized_length(), Some(5));

    let removal = DataInfoRemoval::new(50);
    assert_eq!(removal.identifier(), 50);
}
