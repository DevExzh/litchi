use buffa::Message as _;

use super::*;

fn decode(source: &[u8]) -> Result<PaginationSnapshot, DecodeError> {
    decode_pagination(source, DecodeOptions::new(source.len(), 1))
}

#[test]
fn canonical_native_section_matches_projection() -> Result<(), Box<dyn std::error::Error>> {
    let source = litchi_iwa_protos::tp::SectionArchive {
        section_start_kind: Some(2),
        section_page_number_kind: Some(1),
        section_page_number_start: Some(42),
        name: Some("opaque to this projection".to_owned()),
        ..litchi_iwa_protos::tp::SectionArchive::default()
    }
    .encode_to_vec();
    assert_eq!(
        decode(&source)?,
        PaginationSnapshot {
            section_start_kind: Some(2),
            section_page_number_kind: Some(1),
            section_page_number_start: Some(42),
        }
    );
    Ok(())
}

#[test]
fn absent_scalars_and_opaque_unknown_payload_remain_allocation_free()
-> Result<(), Box<dyn std::error::Error>> {
    let source = [0xd2, 0x0c, 0x03, 0xff, 0x00, 0xfe];
    assert_eq!(decode(&source)?, PaginationSnapshot::default());
    Ok(())
}

#[test]
fn malformed_selected_scalar_is_rejected() {
    let Err(error) = decode(&[0xa2, 0x01, 0x01, 0x00]) else {
        panic!("field 20 with a length-delimited wire type must fail");
    };
    assert!(!error.to_string().is_empty());
}

#[test]
fn pagination_profiles_reject_unbounded_buffa_configuration() {
    let hard = usize::try_from(buffa::MAX_MESSAGE_BYTES).expect("hard limit fits usize");
    let excessive = decode_pagination(&[], DecodeOptions::new(hard + 1, 1))
        .expect_err("configured bytes above Buffa's hard limit");
    assert_eq!(
        excessive.resource_limit(),
        Some(DecodeLimit::Bytes {
            observed: hard + 1,
            maximum: hard,
        })
    );

    let zero_nesting = decode_pagination(&[], DecodeOptions::new(1, 0))
        .expect_err("zero recursion is not a valid profile");
    assert_eq!(
        zero_nesting.resource_limit(),
        Some(DecodeLimit::Nesting {
            observed: 0,
            maximum: MAX_RECURSION,
        })
    );

    let too_deep = decode_pagination(&[], DecodeOptions::new(1, MAX_RECURSION + 1))
        .expect_err("recursion above the strict profile");
    assert_eq!(
        too_deep.resource_limit(),
        Some(DecodeLimit::Nesting {
            observed: MAX_RECURSION + 1,
            maximum: MAX_RECURSION,
        })
    );
}

fn push_varint(output: &mut Vec<u8>, mut value: u64) {
    loop {
        let mut byte = u8::try_from(value & 0x7f).expect("varint chunk fits u8");
        value >>= 7;
        if value != 0 {
            byte |= 0x80;
        }
        output.push(byte);
        if value == 0 {
            return;
        }
    }
}

fn push_key(output: &mut Vec<u8>, field: u32, wire_type: u8) {
    push_varint(output, (u64::from(field) << 3) | u64::from(wire_type));
}

fn push_varint_field(output: &mut Vec<u8>, field: u32, value: u64) {
    push_key(output, field, 0);
    push_varint(output, value);
}

fn push_length_field(output: &mut Vec<u8>, field: u32, value: &[u8]) {
    push_key(output, field, 2);
    push_varint(
        output,
        u64::try_from(value.len()).expect("fixture length fits u64"),
    );
    output.extend_from_slice(value);
}

#[derive(Clone, Copy)]
struct AggregateInput<'name> {
    inherit: Option<bool>,
    first: Option<bool>,
    even_odd: Option<bool>,
    start: Option<u32>,
    numbering: Option<u32>,
    page: Option<u32>,
    name: Option<&'name str>,
    hides: Option<bool>,
}

fn aggregate_payload(input: AggregateInput<'_>) -> Vec<u8> {
    let mut source = Vec::new();
    for (field, value) in [
        (INHERIT_HEADER_FOOTER_FIELD, input.inherit),
        (FIRST_PAGE_DIFFERENT_FIELD, input.first),
        (EVEN_ODD_PAGES_DIFFERENT_FIELD, input.even_odd),
    ] {
        if let Some(value) = value {
            push_varint_field(&mut source, field, u64::from(value));
        }
    }
    for (field, value) in [
        (SECTION_START_FIELD, input.start),
        (PAGE_NUMBERING_FIELD, input.numbering),
        (STARTING_PAGE_NUMBER_FIELD, input.page),
    ] {
        if let Some(value) = value {
            push_varint_field(&mut source, field, u64::from(value));
        }
    }
    if let Some(name) = input.name {
        push_length_field(&mut source, SECTION_NAME_FIELD, name.as_bytes());
    }
    if let Some(value) = input.hides {
        push_varint_field(
            &mut source,
            FIRST_PAGE_HIDES_HEADER_FOOTER_FIELD,
            u64::from(value),
        );
    }
    source
}

fn generous(source: &[u8]) -> DecodeOptions {
    DecodeOptions::new(source.len().max(1), MAX_RECURSION)
        .with_max_fields(usize::MAX)
        .with_max_work_bytes(usize::MAX)
        .with_max_name_bytes(source.len())
}

#[test]
fn aggregate_lazy_view_borrows_every_presence_sensitive_setting() {
    let source = aggregate_payload(AggregateInput {
        inherit: Some(true),
        first: Some(false),
        even_odd: Some(true),
        start: Some(2),
        numbering: Some(7),
        page: Some(u32::MAX),
        name: Some("Borrowed 章節"),
        hides: Some(false),
    });
    let (snapshot, report) =
        decode_section_settings_with_report(&source, generous(&source)).expect("valid settings");
    assert_eq!(snapshot.inherit_previous_header_footer(), Some(true));
    assert_eq!(
        snapshot.section_template_first_page_different(),
        Some(false)
    );
    assert_eq!(
        snapshot.section_template_even_odd_pages_different(),
        Some(true)
    );
    assert_eq!(snapshot.section_start_kind(), Some(2));
    assert_eq!(snapshot.section_page_number_kind(), Some(7));
    assert_eq!(snapshot.section_page_number_start(), Some(u32::MAX));
    assert_eq!(snapshot.name(), Some("Borrowed 章節"));
    assert_eq!(
        snapshot.section_template_first_page_hides_header_footer(),
        Some(false)
    );
    let name = snapshot.name().expect("name present");
    let offset = name.as_ptr() as usize - source.as_ptr() as usize;
    assert_eq!(&source[offset..offset + name.len()], name.as_bytes());
    assert_eq!(report.fields(), 8);
    assert_eq!(report.work_bytes(), source.len() * 2);
    assert_eq!(report.max_depth(), 1);
    assert_eq!(report.name_bytes(), name.len());
}

#[test]
fn aggregate_projection_reads_graph_references_without_reencoding_unknowns()
-> Result<(), Box<dyn std::error::Error>> {
    let source = litchi_iwa_protos::tp::SectionArchive {
        first_section_template_page: Some(litchi_iwa_protos::tsp::Reference {
            identifier: 41,
            deprecated_type: Some(-7),
            deprecated_is_external: Some(false),
        }),
        even_section_template_page: Some(litchi_iwa_protos::tsp::Reference {
            identifier: 42,
            deprecated_type: Some(9),
            deprecated_is_external: Some(true),
        }),
        odd_section_template_page: Some(litchi_iwa_protos::tsp::Reference {
            identifier: 43,
            ..litchi_iwa_protos::tsp::Reference::default()
        }),
        name: Some("Graph section".to_owned()),
        user_defined_guide_storage: Some(litchi_iwa_protos::tsp::Reference {
            identifier: 44,
            ..litchi_iwa_protos::tsp::Reference::default()
        }),
        ..litchi_iwa_protos::tp::SectionArchive::default()
    }
    .encode_to_vec();
    let mut with_unknown = source.clone();
    push_varint_field(&mut with_unknown, 99, 0xfeed);
    let snapshot = decode_section_settings(&with_unknown, generous(&with_unknown))?;
    assert_eq!(snapshot.name(), Some("Graph section"));
    assert_eq!(
        snapshot
            .first_section_template_page()
            .map(|reference| reference.identifier().get()),
        Some(41)
    );
    assert_eq!(
        snapshot
            .first_section_template_page()
            .and_then(|reference| reference.deprecated_type()),
        Some(-7)
    );
    assert_eq!(
        snapshot
            .even_section_template_page()
            .map(|reference| reference.identifier().get()),
        Some(42)
    );
    assert_eq!(
        snapshot
            .odd_section_template_page()
            .map(|reference| reference.identifier().get()),
        Some(43)
    );
    assert_eq!(
        snapshot
            .user_defined_guide_storage()
            .map(|reference| reference.identifier().get()),
        Some(44)
    );
    assert!(with_unknown.starts_with(&source));
    assert!(with_unknown.len() > source.len());
    Ok(())
}

#[test]
fn aggregate_reference_work_is_exact_and_inclusive() {
    let reference = litchi_iwa_protos::tsp::Reference {
        identifier: 41,
        deprecated_type: Some(-7),
        deprecated_is_external: Some(false),
    }
    .encode_to_vec();
    let mut source = Vec::new();
    for field in [
        FIRST_TEMPLATE_FIELD,
        EVEN_TEMPLATE_FIELD,
        ODD_TEMPLATE_FIELD,
        GUIDE_STORAGE_FIELD,
    ] {
        push_length_field(&mut source, field, &reference);
    }
    // The large unknown payload is scanned by each full-root pass, but it
    // is not a selected nested view and must not receive a nested charge.
    push_length_field(&mut source, 99, &[0xff; 257]);

    let (_, report) = decode_section_settings_with_report(&source, generous(&source))
        .expect("valid aggregate references");
    let expected_work = source.len() * 2 + reference.len() * 4 * 2;
    assert_eq!(report.work_bytes(), expected_work);
    assert_eq!(report.fields(), 5 + 4 * 3);
    assert_eq!(report.max_depth(), 2);

    let exact = DecodeOptions::new(source.len(), report.max_depth())
        .with_max_fields(report.fields())
        .with_max_work_bytes(expected_work)
        .with_max_name_bytes(source.len());
    assert!(decode_section_settings(&source, exact).is_ok());

    let over_limit = DecodeOptions::new(source.len(), report.max_depth())
        .with_max_fields(report.fields())
        .with_max_work_bytes(expected_work - 1)
        .with_max_name_bytes(source.len());
    let error = decode_section_settings(&source, over_limit)
        .expect_err("one byte below nested aggregate work must fail");
    assert_eq!(
        error.resource_limit(),
        Some(DecodeLimit::Work {
            observed: expected_work,
            maximum: expected_work - 1,
        })
    );
}

#[test]
fn name_projection_routes_only_field_26_and_preserves_name_guards() {
    let mut source = Vec::new();
    // These records are valid wire values but intentionally malformed for
    // the aggregate settings projection. A name-only ingress must leave
    // their interpretation to the existing section decoder.
    push_length_field(&mut source, FIRST_TEMPLATE_FIELD, &[0xff]);
    push_length_field(&mut source, SECTION_NAME_FIELD, "Chapter 章".as_bytes());
    push_length_field(&mut source, FIRST_PAGE_HIDES_HEADER_FOOTER_FIELD, &[0x01]);
    push_varint_field(&mut source, 99, 0xfeed);
    let original = source.clone();

    let name = decode_section_name(&source, generous(&source)).expect("name projection");
    assert_eq!(name, Some("Chapter 章"));
    assert_eq!(
        source, original,
        "the projection must not rewrite source bytes"
    );

    let limited = decode_section_name(
        &source,
        generous(&source).with_max_name_bytes("Chapter 章".len() - 1),
    )
    .expect_err("name bytes must be charged before projection");
    assert_eq!(
        limited.resource_limit(),
        Some(DecodeLimit::NameBytes {
            observed: "Chapter 章".len(),
            maximum: "Chapter 章".len() - 1,
        })
    );

    let mut duplicate = Vec::new();
    push_length_field(&mut duplicate, SECTION_NAME_FIELD, b"one");
    push_length_field(&mut duplicate, SECTION_NAME_FIELD, b"two");
    assert!(decode_section_name(&duplicate, generous(&duplicate)).is_err());

    for name in [&[0xff][..], b"bad\0name"] {
        let mut malformed = Vec::new();
        push_length_field(&mut malformed, SECTION_NAME_FIELD, name);
        assert!(decode_section_name(&malformed, generous(&malformed)).is_err());
    }
}

#[test]
fn graph_reference_projection_rejects_duplicate_or_malformed_nested_values() {
    let reference = litchi_iwa_protos::tsp::Reference {
        identifier: 41,
        ..litchi_iwa_protos::tsp::Reference::default()
    }
    .encode_to_vec();
    let mut duplicate = Vec::new();
    push_length_field(&mut duplicate, FIRST_TEMPLATE_FIELD, &reference);
    push_length_field(&mut duplicate, FIRST_TEMPLATE_FIELD, &reference);
    assert!(decode_section_settings(&duplicate, generous(&duplicate)).is_err());

    let mut missing_identifier = Vec::new();
    push_length_field(&mut missing_identifier, FIRST_TEMPLATE_FIELD, &[0x10, 0x01]);
    assert!(decode_section_settings(&missing_identifier, generous(&missing_identifier)).is_err());

    let mut noncanonical_bool = Vec::new();
    let mut nested = Vec::new();
    push_varint_field(&mut nested, REFERENCE_IDENTIFIER_FIELD, 41);
    push_varint_field(&mut nested, REFERENCE_DEPRECATED_EXTERNAL_FIELD, 2);
    push_length_field(&mut noncanonical_bool, FIRST_TEMPLATE_FIELD, &nested);
    assert!(decode_section_settings(&noncanonical_bool, generous(&noncanonical_bool)).is_err());
}

#[test]
fn all_presence_combinations_remain_distinct() {
    let booleans = [None, Some(false), Some(true)];
    let starts = [None, Some(0), Some(u32::MAX)];
    let pages = [None, Some(1), Some(u32::MAX)];
    let names = [None, Some(""), Some("Named")];
    for inherit in booleans {
        for first in booleans {
            for even_odd in booleans {
                for hides in booleans {
                    for start in starts {
                        for numbering in starts {
                            for page in pages {
                                for name in names {
                                    let input = AggregateInput {
                                        inherit,
                                        first,
                                        even_odd,
                                        start,
                                        numbering,
                                        page,
                                        name,
                                        hides,
                                    };
                                    let source = aggregate_payload(input);
                                    let snapshot =
                                        decode_section_settings(&source, generous(&source))
                                            .expect("presence combination");
                                    assert_eq!(snapshot.inherit_previous_header_footer(), inherit);
                                    assert_eq!(
                                        snapshot.section_template_first_page_different(),
                                        first
                                    );
                                    assert_eq!(
                                        snapshot.section_template_even_odd_pages_different(),
                                        even_odd
                                    );
                                    assert_eq!(snapshot.section_start_kind(), start);
                                    assert_eq!(snapshot.section_page_number_kind(), numbering);
                                    assert_eq!(snapshot.section_page_number_start(), page);
                                    assert_eq!(snapshot.name(), name);
                                    assert_eq!(
                                        snapshot.section_template_first_page_hides_header_footer(),
                                        hides
                                    );
                                }
                            }
                        }
                    }
                }
            }
        }
    }
}

#[test]
fn pagination_projection_remains_isolated_from_new_selected_fields() {
    let mut source = Vec::new();
    push_varint_field(&mut source, INHERIT_HEADER_FOOTER_FIELD, 2);
    push_length_field(&mut source, SECTION_NAME_FIELD, &[0xff]);
    push_varint_field(&mut source, SECTION_START_FIELD, 2);
    assert_eq!(
        decode_pagination(&source, DecodeOptions::new(source.len(), 1))
            .expect("non-pagination fields stay opaque"),
        PaginationSnapshot {
            section_start_kind: Some(2),
            section_page_number_kind: None,
            section_page_number_start: None,
        }
    );
    assert!(decode_section_settings(&source, generous(&source)).is_err());
}

#[test]
fn pagination_projection_enforces_inclusive_field_and_work_limits() {
    let mut source = Vec::new();
    push_varint_field(&mut source, 99, 1);
    push_varint_field(&mut source, 100, 2);
    let work = source.len() * 2;

    let exact = DecodeOptions::new(source.len(), 1)
        .with_max_fields(2)
        .with_max_work_bytes(work);
    assert!(decode_pagination(&source, exact).is_ok());

    let field_error = decode_pagination(
        &source,
        DecodeOptions::new(source.len(), 1)
            .with_max_fields(1)
            .with_max_work_bytes(work),
    )
    .expect_err("the second field exceeds the strict field budget");
    assert_eq!(
        field_error.resource_limit(),
        Some(DecodeLimit::Fields {
            observed: 2,
            maximum: 1,
        })
    );

    let work_error = decode_pagination(
        &source,
        DecodeOptions::new(source.len(), 1)
            .with_max_fields(2)
            .with_max_work_bytes(work - 1),
    )
    .expect_err("the strict-plus-projection scan exceeds work");
    assert_eq!(
        work_error.resource_limit(),
        Some(DecodeLimit::Work {
            observed: work,
            maximum: work - 1,
        })
    );
}

#[test]
fn every_selected_field_rejects_duplicates_and_wrong_wire_types() {
    let selected = [
        INHERIT_HEADER_FOOTER_FIELD,
        FIRST_PAGE_DIFFERENT_FIELD,
        EVEN_ODD_PAGES_DIFFERENT_FIELD,
        SECTION_START_FIELD,
        PAGE_NUMBERING_FIELD,
        STARTING_PAGE_NUMBER_FIELD,
        SECTION_NAME_FIELD,
        FIRST_PAGE_HIDES_HEADER_FOOTER_FIELD,
    ];
    for field in selected {
        let mut duplicate = Vec::new();
        if field == SECTION_NAME_FIELD {
            push_length_field(&mut duplicate, field, b"one");
            push_length_field(&mut duplicate, field, b"two");
        } else {
            push_varint_field(&mut duplicate, field, 1);
            push_varint_field(&mut duplicate, field, 1);
        }
        assert!(
            decode_section_settings(&duplicate, generous(&duplicate)).is_err(),
            "duplicate field {field}"
        );

        let mut wrong_wire = Vec::new();
        if field == SECTION_NAME_FIELD {
            push_varint_field(&mut wrong_wire, field, 1);
        } else {
            push_length_field(&mut wrong_wire, field, &[1]);
        }
        assert!(
            decode_section_settings(&wrong_wire, generous(&wrong_wire)).is_err(),
            "wrong wire field {field}"
        );
    }
}

#[test]
fn selected_scalars_and_name_reject_noncanonical_or_invalid_values() {
    for field in [
        INHERIT_HEADER_FOOTER_FIELD,
        FIRST_PAGE_DIFFERENT_FIELD,
        EVEN_ODD_PAGES_DIFFERENT_FIELD,
        FIRST_PAGE_HIDES_HEADER_FOOTER_FIELD,
    ] {
        let mut source = Vec::new();
        push_varint_field(&mut source, field, 2);
        assert!(decode_section_settings(&source, generous(&source)).is_err());
    }

    for field in [
        SECTION_START_FIELD,
        PAGE_NUMBERING_FIELD,
        STARTING_PAGE_NUMBER_FIELD,
    ] {
        let mut source = Vec::new();
        push_varint_field(&mut source, field, u64::from(u32::MAX) + 1);
        assert!(decode_section_settings(&source, generous(&source)).is_err());
    }

    let mut page_zero = Vec::new();
    push_varint_field(&mut page_zero, STARTING_PAGE_NUMBER_FIELD, 0);
    assert!(decode_section_settings(&page_zero, generous(&page_zero)).is_err());

    for name in [&[0xff][..], b"bad\0name"] {
        let mut source = Vec::new();
        push_length_field(&mut source, SECTION_NAME_FIELD, name);
        assert!(decode_section_settings(&source, generous(&source)).is_err());
    }

    assert!(decode_section_settings(&[0], DecodeOptions::new(1, 1)).is_err());
    let overlong_key = [0x88, 0x81, 0x00, 0x00];
    assert!(
        decode_section_settings(&overlong_key, DecodeOptions::new(overlong_key.len(), 1)).is_err()
    );
    let overlong_value = [0x88, 0x01, 0x80, 0x00];
    assert!(
        decode_section_settings(&overlong_value, DecodeOptions::new(overlong_value.len(), 1))
            .is_err()
    );
    let overlong_length = [0xd2, 0x01, 0x80, 0x00];
    assert!(
        decode_section_settings(
            &overlong_length,
            DecodeOptions::new(overlong_length.len(), 1)
        )
        .is_err()
    );
}

#[test]
fn truncated_and_reserved_wire_forms_fail_without_panicking() {
    let malformed = [
        &[0x09, 0x00][..],
        &[0x12, 0x02, 0x00][..],
        &[0x0d, 0x00][..],
        &[0x0e][..],
        &[0x0f][..],
        &[0x08, 0x80][..],
        &[
            0x08, 0xff, 0xff, 0xff, 0xff, 0xff, 0xff, 0xff, 0xff, 0xff, 0x02,
        ][..],
    ];
    for source in malformed {
        assert!(decode_section_settings(source, DecodeOptions::new(source.len(), 2)).is_err());
    }
}

#[test]
fn exact_aggregate_limits_are_inclusive_and_typed() {
    let source = aggregate_payload(AggregateInput {
        inherit: Some(true),
        first: Some(false),
        even_odd: Some(true),
        start: Some(2),
        numbering: Some(1),
        page: Some(42),
        name: Some("Limits"),
        hides: Some(false),
    });
    let (_, exact) =
        decode_section_settings_with_report(&source, generous(&source)).expect("baseline");
    let exact_options = DecodeOptions::new(source.len(), exact.max_depth())
        .with_max_fields(exact.fields())
        .with_max_work_bytes(exact.work_bytes())
        .with_max_name_bytes(exact.name_bytes());
    assert!(decode_section_settings(&source, exact_options).is_ok());

    let cases = [
        (
            DecodeOptions::new(source.len() - 1, exact.max_depth())
                .with_max_fields(exact.fields())
                .with_max_work_bytes(exact.work_bytes())
                .with_max_name_bytes(exact.name_bytes()),
            DecodeLimit::Bytes {
                observed: source.len(),
                maximum: source.len() - 1,
            },
        ),
        (
            DecodeOptions::new(source.len(), exact.max_depth())
                .with_max_fields(exact.fields() - 1)
                .with_max_work_bytes(exact.work_bytes())
                .with_max_name_bytes(exact.name_bytes()),
            DecodeLimit::Fields {
                observed: exact.fields(),
                maximum: exact.fields() - 1,
            },
        ),
        (
            DecodeOptions::new(source.len(), exact.max_depth())
                .with_max_fields(exact.fields())
                .with_max_work_bytes(exact.work_bytes() - 1)
                .with_max_name_bytes(exact.name_bytes()),
            DecodeLimit::Work {
                observed: exact.work_bytes(),
                maximum: exact.work_bytes() - 1,
            },
        ),
        (
            DecodeOptions::new(source.len(), exact.max_depth())
                .with_max_fields(exact.fields())
                .with_max_work_bytes(exact.work_bytes())
                .with_max_name_bytes(exact.name_bytes() - 1),
            DecodeLimit::NameBytes {
                observed: exact.name_bytes(),
                maximum: exact.name_bytes() - 1,
            },
        ),
    ];
    for (options, expected) in cases {
        let error = decode_section_settings(&source, options).expect_err("limit must fail");
        assert_eq!(error.resource_limit(), Some(expected));
    }

    let zero_nesting =
        decode_section_settings(&[], DecodeOptions::new(1, 0)).expect_err("zero nesting");
    assert_eq!(
        zero_nesting.resource_limit(),
        Some(DecodeLimit::Nesting {
            observed: 0,
            maximum: MAX_RECURSION,
        })
    );
    let hard = usize::try_from(buffa::MAX_MESSAGE_BYTES).expect("hard limit fits usize");
    let excessive =
        decode_section_settings(&[], DecodeOptions::new(hard + 1, 1)).expect_err("hard byte limit");
    assert_eq!(
        excessive.resource_limit(),
        Some(DecodeLimit::Bytes {
            observed: hard + 1,
            maximum: hard,
        })
    );
}

#[test]
fn canonical_unknown_records_and_groups_are_bounded_but_opaque() {
    let mut source = Vec::new();
    push_varint_field(&mut source, 100, 7);
    push_key(&mut source, 101, 1);
    source.extend_from_slice(&u64::MAX.to_le_bytes());
    push_length_field(&mut source, 102, &[0xff, 0x00]);
    push_key(&mut source, 103, 5);
    source.extend_from_slice(&[1, 2, 3, 4]);
    push_key(&mut source, 104, 3);
    push_varint_field(&mut source, 105, 9);
    push_key(&mut source, 104, 4);
    push_varint_field(&mut source, INHERIT_HEADER_FOOTER_FIELD, 1);
    let (snapshot, report) =
        decode_section_settings_with_report(&source, generous(&source)).expect("opaque fields");
    assert_eq!(snapshot.inherit_previous_header_footer(), Some(true));
    assert_eq!(report.fields(), 8);
    assert_eq!(report.max_depth(), 2);
    assert_eq!(report.work_bytes(), source.len() * 2);

    let mut unterminated = Vec::new();
    push_key(&mut unterminated, 104, 3);
    push_varint_field(&mut unterminated, 105, 9);
    assert!(decode_section_settings(&unterminated, generous(&unterminated)).is_err());
    let mut mismatched = Vec::new();
    push_key(&mut mismatched, 104, 3);
    push_key(&mut mismatched, 105, 4);
    assert!(decode_section_settings(&mismatched, generous(&mismatched)).is_err());
}

#[test]
fn four_thousand_to_eight_thousand_field_routing_scales_linearly() {
    fn wide(fields: usize) -> Vec<u8> {
        let mut source = Vec::new();
        for index in 0..fields {
            push_varint_field(
                &mut source,
                100,
                u64::try_from(index).expect("field index fits u64"),
            );
        }
        source
    }

    const SMALL: usize = 4_096;
    const LARGE: usize = 8_192;
    let small_source = wide(SMALL);
    let large_source = wide(LARGE);
    let (_, small) = decode_section_settings_with_report(
        &small_source,
        DecodeOptions::new(small_source.len(), 1)
            .with_max_fields(SMALL)
            .with_max_work_bytes(usize::MAX),
    )
    .expect("small routing");
    let (_, large) = decode_section_settings_with_report(
        &large_source,
        DecodeOptions::new(large_source.len(), 1)
            .with_max_fields(LARGE)
            .with_max_work_bytes(usize::MAX),
    )
    .expect("large routing");
    assert_eq!(small.fields(), SMALL);
    assert_eq!(large.fields(), LARGE);
    assert_eq!(small.work_bytes(), small_source.len() * 2);
    assert_eq!(large.work_bytes(), large_source.len() * 2);
    assert!(large_source.len() * 10 <= small_source.len() * 23);
    assert!(large.fields() * 10 <= small.fields() * 23);
    assert!(large.work_bytes() * 10 <= small.work_bytes() * 23);

    let field_error = decode_section_settings(
        &large_source,
        DecodeOptions::new(large_source.len(), 1)
            .with_max_fields(LARGE - 1)
            .with_max_work_bytes(large.work_bytes()),
    )
    .expect_err("field ceiling");
    assert_eq!(
        field_error.resource_limit(),
        Some(DecodeLimit::Fields {
            observed: LARGE,
            maximum: LARGE - 1,
        })
    );
}
