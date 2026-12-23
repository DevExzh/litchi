use super::*;

fn field_bytes(number: u32, payload: &[u8]) -> Vec<u8> {
    let mut output = Vec::new();
    append_varint(&mut output, u64::from(number << 3 | 2));
    append_varint(&mut output, payload.len() as u64);
    output.extend_from_slice(payload);
    output
}

fn field_bool(number: u32, value: bool) -> Vec<u8> {
    let mut output = Vec::new();
    append_bool(&mut output, number, value);
    output
}

fn source() -> Vec<u8> {
    let mut drawable = Vec::new();
    drawable.extend(field_bytes(
        DRAWABLE_HYPERLINK_FIELD,
        b"https://example.test",
    ));
    drawable.extend(field_bool(DRAWABLE_LOCKED_FIELD, false));
    drawable.extend(field_bytes(
        DRAWABLE_ACCESSIBILITY_DESCRIPTION_FIELD,
        "Accessible ✨".as_bytes(),
    ));
    drawable.extend([0x7a, 0x03, 0x01, 0x02, 0x03]);
    let mut root = field_bytes(MOVIE_SUPER_FIELD, &drawable);
    root.extend([0x12, 0x01, 0x7f]);
    root
}

#[test]
fn decode_preserves_presence_and_unknown_spans() {
    let source = source();
    let snapshot = decode_movie_properties(&source, DecodeOptions::for_source(&source)).unwrap();
    assert_eq!(snapshot.hyperlink(), Some("https://example.test"));
    assert_eq!(snapshot.locked(), Some(false));
    assert_eq!(snapshot.aspect_ratio_locked(), None);
    assert_eq!(snapshot.accessibility_description(), Some("Accessible ✨"));
}

#[test]
fn rewrite_preserves_unknown_spans_and_supports_clear() {
    let source = source();
    let options = DecodeOptions::for_source(&source);
    let write = MoviePropertiesWrite::preserve()
        .set_hyperlink("https://changed.test")
        .set_locked(true)
        .clear_accessibility_description();
    let output = rewrite_movie_properties(&source, write, options).unwrap();
    assert!(
        output
            .windows(5)
            .any(|window| window == [0x7a, 0x03, 0x01, 0x02, 0x03])
    );
    assert!(output.ends_with(&[0x12, 0x01, 0x7f]));
    let snapshot = decode_movie_properties(&output, DecodeOptions::for_source(&output)).unwrap();
    assert_eq!(snapshot.hyperlink(), Some("https://changed.test"));
    assert_eq!(snapshot.locked(), Some(true));
    assert_eq!(snapshot.accessibility_description(), None);
}

#[test]
fn explicit_false_is_distinct_from_absence() {
    let source = field_bytes(MOVIE_SUPER_FIELD, &[]);
    let options = DecodeOptions::for_source(&source);
    let output = rewrite_movie_properties(
        &source,
        MoviePropertiesWrite::preserve().set_locked(false),
        options,
    )
    .unwrap();
    assert_eq!(
        decode_movie_properties(&output, DecodeOptions::for_source(&output))
            .unwrap()
            .locked(),
        Some(false)
    );
}

#[test]
fn malformed_owned_fields_are_rejected() {
    let duplicate = [
        field_bytes(MOVIE_SUPER_FIELD, &[]),
        field_bytes(MOVIE_SUPER_FIELD, &[]),
    ]
    .concat();
    assert!(decode_movie_properties(&duplicate, DecodeOptions::for_source(&duplicate)).is_err());
    let wrong_wire = [0x08, 0x01, 0x01];
    assert!(decode_movie_properties(&wrong_wire, DecodeOptions::for_source(&wrong_wire)).is_err());
    let duplicate_hyperlink = field_bytes(
        MOVIE_SUPER_FIELD,
        &[
            field_bytes(DRAWABLE_HYPERLINK_FIELD, b"a"),
            field_bytes(DRAWABLE_HYPERLINK_FIELD, b"b"),
        ]
        .concat(),
    );
    assert!(
        decode_movie_properties(
            &duplicate_hyperlink,
            DecodeOptions::for_source(&duplicate_hyperlink),
        )
        .is_err()
    );
    let wrong_hyperlink_wire = field_bytes(MOVIE_SUPER_FIELD, &[0x20, 0x01]);
    assert!(
        decode_movie_properties(
            &wrong_hyperlink_wire,
            DecodeOptions::for_source(&wrong_hyperlink_wire),
        )
        .is_err()
    );
    let overlong_key = field_bytes(MOVIE_SUPER_FIELD, &[0xa2, 0x80, 0x00, 0x01, b'x']);
    assert!(
        decode_movie_properties(&overlong_key, DecodeOptions::for_source(&overlong_key),).is_err()
    );
    let overlong_length = field_bytes(MOVIE_SUPER_FIELD, &[0x22, 0x81, 0x00, b'x']);
    assert!(
        decode_movie_properties(
            &overlong_length,
            DecodeOptions::for_source(&overlong_length),
        )
        .is_err()
    );
    let invalid_utf8 = field_bytes(DRAWABLE_HYPERLINK_FIELD, &[0xff]);
    let source = field_bytes(MOVIE_SUPER_FIELD, &invalid_utf8);
    assert!(decode_movie_properties(&source, DecodeOptions::for_source(&source)).is_err());
    let noncanonical_bool = [0x0a, 0x04, 0x28, 0x80, 0x00, 0x00];
    assert!(
        decode_movie_properties(
            &noncanonical_bool,
            DecodeOptions::for_source(&noncanonical_bool)
        )
        .is_err()
    );
}

#[test]
fn prepared_execution_enforces_every_reported_axis() {
    let source = source();
    let options = DecodeOptions::for_source(&source);
    let prepared = prepare_movie_properties_rewrite(
        &source,
        MoviePropertiesWrite::preserve().set_hyperlink("https://changed.example.test"),
        options,
    )
    .unwrap();
    let requirements = prepared.execution_requirements();
    let prepare_report = prepared.prepare_report();
    assert!(prepare_report.fields() > 0);
    assert!(requirements.fields > 0);
    assert!(prepare_report.work_bytes() > 0);
    assert!(requirements.work_bytes > 0);
    assert!(prepare_report.allocations() > 0);
    assert!(requirements.allocations > 0);
    assert!(requirements.retained_bytes >= source.len());
    assert!(prepare_report.scratch_bytes() > 0);
    assert!(requirements.scratch_bytes > 0);
    assert!(requirements.max_depth > 0);
    assert!(
        prepared
            .execute(requirements.exact())
            .unwrap()
            .report()
            .changed()
    );

    let checks = [
        (
            requirements.fields,
            requirements.exact().with_fields(requirements.fields - 1),
            DecodeLimit::Fields {
                observed: requirements.fields,
                maximum: requirements.fields - 1,
            },
        ),
        (
            requirements.work_bytes,
            requirements
                .exact()
                .with_work_bytes(requirements.work_bytes - 1),
            DecodeLimit::Work {
                observed: requirements.work_bytes,
                maximum: requirements.work_bytes - 1,
            },
        ),
        (
            requirements.output_bytes,
            requirements
                .exact()
                .with_output_bytes(requirements.output_bytes - 1),
            DecodeLimit::Output {
                observed: requirements.output_bytes,
                maximum: requirements.output_bytes - 1,
            },
        ),
        (
            requirements.allocations,
            requirements
                .exact()
                .with_allocations(requirements.allocations - 1),
            DecodeLimit::Allocations {
                observed: requirements.allocations,
                maximum: requirements.allocations - 1,
            },
        ),
        (
            requirements.retained_bytes,
            requirements
                .exact()
                .with_retained_bytes(requirements.retained_bytes - 1),
            DecodeLimit::Retained {
                observed: requirements.retained_bytes,
                maximum: requirements.retained_bytes - 1,
            },
        ),
        (
            requirements.scratch_bytes,
            requirements
                .exact()
                .with_scratch_bytes(requirements.scratch_bytes - 1),
            DecodeLimit::Scratch {
                observed: requirements.scratch_bytes,
                maximum: requirements.scratch_bytes - 1,
            },
        ),
    ];
    for (observed, limits, expected) in checks {
        assert!(observed > 0);
        assert_eq!(
            prepared.execute(limits).unwrap_err().resource_limit(),
            Some(expected)
        );
    }
    if requirements.max_depth > 0 {
        assert_eq!(
            prepared
                .execute(
                    requirements
                        .exact()
                        .with_max_depth(requirements.max_depth - 1)
                )
                .unwrap_err()
                .resource_limit(),
            Some(DecodeLimit::Nesting {
                observed: requirements.max_depth,
                maximum: requirements.max_depth - 1,
            })
        );
    }
}

#[test]
fn exact_noop_preserves_every_byte_and_empty_presence() {
    let mut drawable = Vec::new();
    drawable.extend(field_bytes(DRAWABLE_HYPERLINK_FIELD, b""));
    drawable.extend(field_bool(DRAWABLE_LOCKED_FIELD, false));
    drawable.extend(field_bytes(
        DRAWABLE_ACCESSIBILITY_DESCRIPTION_FIELD,
        "日本語 ✨".as_bytes(),
    ));
    drawable.extend([0x4b, 0x88, 0x80, 0x00, 0x01, 0x4c]);
    let source = field_bytes(MOVIE_SUPER_FIELD, &drawable);
    let options = DecodeOptions::for_source(&source);
    let snapshot = decode_movie_properties(&source, options).unwrap();
    assert_eq!(snapshot.hyperlink(), Some(""));
    assert_eq!(snapshot.locked(), Some(false));
    assert_eq!(snapshot.accessibility_description(), Some("日本語 ✨"));
    let output =
        rewrite_movie_properties(&source, MoviePropertiesWrite::preserve(), options).unwrap();
    assert_eq!(output, source);
    let output = rewrite_movie_properties(
        &source,
        MoviePropertiesWrite::new(Some(""), Some(false), None, Some("日本語 ✨")),
        options,
    )
    .unwrap();
    assert_eq!(output, source);
    let cleared = rewrite_movie_properties(
        &source,
        MoviePropertiesWrite::preserve().clear_hyperlink(),
        options,
    )
    .unwrap();
    assert_eq!(
        decode_movie_properties(&cleared, DecodeOptions::for_source(&cleared))
            .unwrap()
            .hyperlink(),
        None
    );
    assert!(
        cleared
            .windows(6)
            .any(|window| window == [0x4b, 0x88, 0x80, 0x00, 0x01, 0x4c])
    );
}

#[test]
fn length_prefix_boundaries_are_rewritten_without_losing_opaque_fields() {
    let mut drawable = Vec::new();
    drawable.extend(field_bytes(DRAWABLE_HYPERLINK_FIELD, &[b'a'; 125]));
    drawable.extend([0x7a, 0x03, 0x01, 0x02, 0x03]);
    let source = field_bytes(MOVIE_SUPER_FIELD, &drawable);
    let options = DecodeOptions::for_source(&source).with_max_output_bytes(source.len() * 3);
    let output = rewrite_movie_properties(
        &source,
        MoviePropertiesWrite::preserve().set_hyperlink(&"b".repeat(128)),
        options,
    )
    .unwrap();
    assert!(
        output
            .windows(5)
            .any(|window| window == [0x7a, 0x03, 0x01, 0x02, 0x03])
    );
    assert_eq!(
        decode_movie_properties(&output, DecodeOptions::for_source(&output))
            .unwrap()
            .hyperlink()
            .map(str::len),
        Some(128)
    );
}

mod group_depth {
    use super::*;

    #[test]
    fn empty_group_counts_towards_rewrite_depth() {
        let source = field_bytes(MOVIE_SUPER_FIELD, &[0x53, 0x54]);
        let options = DecodeOptions::for_source(&source);
        let (_, report) = decode_movie_properties_with_report(&source, options).unwrap();
        assert_eq!(report.max_depth(), 3);
        let output = rewrite_movie_properties(
            &source,
            MoviePropertiesWrite::preserve().set_locked(true),
            options.with_recursion_limit(report.max_depth()),
        )
        .unwrap();
        assert!(output.windows(2).any(|bytes| bytes == [0x53, 0x54]));
    }
}

#[test]
fn unknown_group_depth_is_bounded_and_preserved() {
    let drawable = [0x4b, 0x88, 0x80, 0x00, 0x01, 0x4c];
    let source = field_bytes(MOVIE_SUPER_FIELD, &drawable);
    assert!(decode_movie_properties(&source, DecodeOptions::for_source(&source)).is_ok());
    let shallow = DecodeOptions::for_source(&source).with_recursion_limit(2);
    assert_eq!(
        decode_movie_properties(&source, shallow)
            .unwrap_err()
            .resource_limit(),
        Some(DecodeLimit::Nesting {
            observed: 3,
            maximum: 2,
        })
    );
    let output = rewrite_movie_properties(
        &source,
        MoviePropertiesWrite::preserve().set_locked(true),
        DecodeOptions::for_source(&source),
    )
    .unwrap();
    assert!(output.windows(6).any(|window| window == drawable));
}

#[test]
fn sizing_rejects_usize_overflow_without_allocating() {
    assert!(length_field_len(DRAWABLE_HYPERLINK_FIELD, usize::MAX).is_err());
}

#[test]
fn candidate_hard_message_ceiling_is_checked_before_execution() {
    let source = source();
    let options = DecodeOptions::for_source(&source).with_max_output_bytes(usize::MAX);
    let hard_maximum = usize::try_from(buffa::MAX_MESSAGE_BYTES).unwrap();
    let observed = hard_maximum.checked_add(1).unwrap();
    assert_eq!(
        validate_candidate_output_size(observed, options)
            .unwrap_err()
            .resource_limit(),
        Some(DecodeLimit::Output {
            observed,
            maximum: hard_maximum,
        })
    );
}
