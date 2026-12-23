use super::*;

fn varint_field(field: u32, value: u64) -> Vec<u8> {
    let mut output = Vec::new();
    append_varint_field(&mut output, field, value);
    output
}

fn ref_payload(identifier: u64) -> Vec<u8> {
    varint_field(REFERENCE_IDENTIFIER_FIELD, identifier)
}

fn length_field(field: u32, payload: &[u8]) -> Vec<u8> {
    let mut output = Vec::new();
    append_length_delimited(&mut output, field, payload);
    output
}

fn minimal() -> Vec<u8> {
    let mut source = length_field(THEME_SUPER_FIELD, &[0xa5, 0x02]);
    source.extend(length_field(THEME_TEMPLATES_FIELD, &ref_payload(4)));
    source.extend(length_field(THEME_TEMPLATES_FIELD, &ref_payload(9)));
    source.extend(length_field(THEME_UUID_FIELD, b"theme-uuid"));
    source.extend(length_field(THEME_DEFAULT_TEMPLATE_FIELD, &ref_payload(7)));
    source.extend(varint_field(THEME_DEFAULT_TEMPLATE_GUESS_FIELD, 1));
    source.extend(length_field(THEME_LIVE_VIDEO_FIELD, &ref_payload(11)));
    source
}

#[test]
fn borrowed_projection_preserves_order_and_selected_values() {
    let source = minimal();
    let snapshot = decode_theme_archive(&source, DecodeOptions::for_source(&source))
        .expect("minimal outer theme should decode");
    assert_eq!(snapshot.super_bytes(), &[0xa5, 0x02]);
    assert_eq!(snapshot.uuid(), Some("theme-uuid"));
    assert_eq!(snapshot.template_count(), 2);
    assert_eq!(
        snapshot
            .templates()
            .map(|value| value.identifier)
            .collect::<Vec<_>>(),
        [4, 9]
    );
    assert_eq!(
        snapshot
            .default_template_slide_node()
            .map(|value| value.identifier),
        Some(7)
    );
    assert_eq!(
        snapshot.default_template_slide_node_is_our_best_guess(),
        Some(true)
    );
    assert_eq!(
        snapshot
            .live_video_source_collection()
            .map(|value| value.identifier),
        Some(11)
    );
}

#[test]
fn selected_malformed_fields_are_rejected_and_unknown_fields_are_opaque() {
    let mut source = minimal();
    source.extend(length_field(4, &[0xff, 0x00]));
    source.extend(length_field(8, &[0xff]));
    source.extend(length_field(10, &[0xfe]));
    source.extend_from_slice(&[0xa0, 0x06, 0x80, 0x00]);
    assert!(decode_theme_archive(&source, DecodeOptions::for_source(&source)).is_ok());

    let missing = length_field(THEME_TEMPLATES_FIELD, &ref_payload(1));
    let error = decode_theme_archive(&missing, DecodeOptions::for_source(&missing))
        .expect_err("required super must be present");
    assert_eq!(
        error.missing_required_field(),
        Some("KN.ThemeArchive.super")
    );

    let mut duplicate = minimal();
    duplicate.extend(length_field(THEME_UUID_FIELD, b"duplicate"));
    let error = decode_theme_archive(&duplicate, DecodeOptions::for_source(&duplicate))
        .expect_err("uuid duplicate must be rejected");
    assert_eq!(
        error.duplicate_singular_field(),
        Some("KN.ThemeArchive.uuid")
    );
}

#[test]
fn native_reference_identifiers_are_non_zero() {
    let source = [
        length_field(THEME_SUPER_FIELD, &[0xa5]),
        length_field(THEME_TEMPLATES_FIELD, &ref_payload(0)),
    ]
    .concat();
    let error = decode_theme_archive(&source, DecodeOptions::for_source(&source))
        .expect_err("zero native identifiers must be rejected");
    assert!(matches!(
        error.kind(),
        DecodeErrorKind::InvalidFormat(message) if message.contains("non-zero")
    ));

    let zero = [ThemeReferenceSnapshot::new(0)];
    let error = ThemeArchiveBuilder::new()
        .with_super(&[1])
        .with_templates(&zero)
        .encode(DecodeOptions::default())
        .expect_err("zero builder identifiers must be rejected before allocation");
    assert!(matches!(
        error.kind(),
        DecodeErrorKind::InvalidFormat(message) if message.contains("non-zero")
    ));

    let error = ThemeArchiveBuilder::new()
        .with_super(&[1])
        .with_default_template_slide_node(ThemeReferenceSnapshot::new(0))
        .encode(DecodeOptions::default())
        .expect_err("zero optional native identifiers must be rejected");
    assert!(matches!(
        error.kind(),
        DecodeErrorKind::InvalidFormat(message) if message.contains("non-zero")
    ));
}

#[test]
fn template_rewrite_preserves_unknown_nested_reference_fields() {
    let mut reference = ref_payload(1);
    reference.extend(length_field(77, b"future-template-field"));
    let source = [
        length_field(THEME_SUPER_FIELD, &[0xa5]),
        length_field(THEME_TEMPLATES_FIELD, &reference),
    ]
    .concat();
    let templates = [ThemeReferenceSnapshot::new(1)];
    let output = rewrite_theme_archive(
        &source,
        ThemeArchiveWrite::new().with_templates(&templates),
        DecodeOptions::for_source(&source),
    )
    .expect("semantic template no-op should rewrite");
    assert_eq!(output, source);
}

#[test]
fn public_resource_policies_are_finite_before_scanning() {
    let source = minimal();
    let error = decode_theme_archive(
        &source,
        DecodeOptions::new(usize::MAX, usize::MAX, usize::MAX, MAX_RECURSION_LIMIT),
    )
    .expect_err("unbounded public policies must be rejected");
    assert_eq!(error.resource_limit(), Some(DecodeLimit::InputBytes));
    let error = decode_theme_archive(
        &source,
        DecodeOptions::for_source(&source).with_max_depth(0),
    )
    .expect_err("zero nesting policies must be rejected");
    assert_eq!(error.resource_limit(), Some(DecodeLimit::Nesting));
}

#[test]
fn rewrite_copies_opaque_spans_and_changes_selected_fields() {
    let mut source = minimal();
    let unknown = length_field(4, &[0x0a, 0x01, 0xff]);
    source.extend_from_slice(&unknown);
    let templates = [
        ThemeReferenceSnapshot::new(19),
        ThemeReferenceSnapshot::new(23),
    ];
    let write = ThemeArchiveWrite::new()
        .with_uuid("replacement")
        .with_templates(&templates)
        .with_live_video_source_collection(ThemeReferenceSnapshot::new(31));
    let options = DecodeOptions::for_source(&source)
        .with_max_output_bytes(source.len() * 3)
        .with_max_retained_bytes(source.len() * 6)
        .with_max_work_bytes(source.len() * 100)
        .with_max_fields(source.len() * 30);
    let output = rewrite_theme_archive(&source, write, options).expect("rewrite should pass");
    let snapshot = decode_theme_archive(&output, DecodeOptions::for_source(&output))
        .expect("rewritten theme should decode");
    assert_eq!(snapshot.uuid(), Some("replacement"));
    assert_eq!(
        snapshot
            .templates()
            .map(|value| value.identifier)
            .collect::<Vec<_>>(),
        [19, 23]
    );
    assert_eq!(
        snapshot
            .live_video_source_collection()
            .map(|value| value.identifier),
        Some(31)
    );
    assert!(output.ends_with(&unknown));
}

#[test]
fn builder_emits_native_order_and_limits_before_allocation() {
    let templates = [
        ThemeReferenceSnapshot::new(2),
        ThemeReferenceSnapshot::new(3),
    ];
    let builder = ThemeArchiveBuilder::new()
        .with_super(&[0x01, 0x02])
        .with_templates(&templates)
        .with_uuid("fresh")
        .with_default_template_slide_node(ThemeReferenceSnapshot::new(5))
        .with_default_template_slide_node_is_our_best_guess(false);
    let output = builder
        .encode(DecodeOptions::default())
        .expect("fresh builder should encode");
    let snapshot = decode_theme_archive(&output, DecodeOptions::for_source(&output))
        .expect("builder output should decode");
    assert_eq!(snapshot.super_bytes(), &[1, 2]);
    assert_eq!(snapshot.uuid(), Some("fresh"));
    assert_eq!(
        snapshot
            .templates()
            .map(|value| value.identifier)
            .collect::<Vec<_>>(),
        [2, 3]
    );
    assert_eq!(
        snapshot.default_template_slide_node_is_our_best_guess(),
        Some(false)
    );
}

#[test]
fn tiny_work_and_output_ceilings_are_one_under() {
    let source = minimal();
    let (_, report) = decode_theme_archive_with_report(&source, DecodeOptions::for_source(&source))
        .expect("baseline report should decode");
    assert!(
        decode_theme_archive(
            &source,
            DecodeOptions::for_source(&source).with_max_work_bytes(report.work_bytes() - 1)
        )
        .is_err()
    );
    assert!(
        decode_theme_archive(
            &source,
            DecodeOptions::for_source(&source).with_max_fields(report.fields() - 1)
        )
        .is_err()
    );
    let excessive_depth = decode_theme_archive(
        &source,
        DecodeOptions::for_source(&source).with_max_depth(MAX_RECURSION_LIMIT + 1),
    )
    .expect_err("public depth above the hard ceiling must be rejected before scanning");
    assert_eq!(excessive_depth.resource_limit(), Some(DecodeLimit::Nesting));
    let builder = ThemeArchiveBuilder::new().with_super(&[1, 2, 3]);
    assert!(
        builder
            .encode(DecodeOptions::default().with_max_output_bytes(1))
            .is_err()
    );
}

#[test]
fn public_depth_ceiling_precedes_malformed_group_scan() {
    let malformed_group = [0x0b, 0x0c];
    let error = decode_theme_archive(
        &malformed_group,
        DecodeOptions::for_source(&malformed_group).with_max_depth(MAX_RECURSION_LIMIT + 1),
    )
    .expect_err("the public depth ceiling must be checked before wire traversal");
    assert_eq!(error.resource_limit(), Some(DecodeLimit::Nesting));
}

#[test]
fn builder_checks_nested_depth_before_candidate_allocation() {
    let templates = [ThemeReferenceSnapshot::new(17)];
    let error = ThemeArchiveBuilder::new()
        .with_super(&[1])
        .with_templates(&templates)
        .encode(DecodeOptions::default().with_max_depth(1))
        .expect_err("a nested reference needs one level below the outer archive");
    assert_eq!(error.resource_limit(), Some(DecodeLimit::Nesting));

    let error = ThemeArchiveBuilder::new()
        .with_super(&[1])
        .encode(DecodeOptions::default().with_max_depth(MAX_RECURSION_LIMIT + 1))
        .expect_err("public depth above the hard ceiling must be rejected");
    assert_eq!(error.resource_limit(), Some(DecodeLimit::Nesting));
}

#[test]
fn prepared_rewrite_exact_limits_include_nested_candidate_and_comparison() {
    let source = minimal();
    let templates = [
        ThemeReferenceSnapshot {
            identifier: 19,
            deprecated_type: Some(-7),
            deprecated_is_external: Some(true),
        },
        ThemeReferenceSnapshot::new(23),
    ];
    let write = ThemeArchiveWrite::new()
        .with_templates(&templates)
        .with_uuid("replacement")
        .with_live_video_source_collection(ThemeReferenceSnapshot::new(31));
    let options = DecodeOptions::for_source(&source)
        .with_max_output_bytes(source.len() * 4)
        .with_max_retained_bytes(source.len() * 8)
        .with_max_work_bytes(source.len() * 200)
        .with_max_fields(source.len() * 100);

    let prepared = prepare_theme_archive_rewrite(&source, write, options)
        .expect("rewrite requirements should be admitted before execution");
    let requirements = prepared.execution_requirements();
    assert_eq!(requirements.max_depth, 2);
    assert!(requirements.fields > 3);
    assert!(requirements.work_bytes > source.len() * 3);

    let error = prepared
        .execute(RewriteExecutionLimits::exact(requirements).with_fields(requirements.fields - 1))
        .expect_err("one field below the candidate transaction must reject preallocation");
    assert_eq!(error.resource_limit(), Some(DecodeLimit::Fields));

    let prepared = prepare_theme_archive_rewrite(&source, write, options)
        .expect("field retry should still prepare without allocation");
    let requirements = prepared.execution_requirements();
    let error = prepared
        .execute(
            RewriteExecutionLimits::exact(requirements)
                .with_work_bytes(requirements.work_bytes - 1),
        )
        .expect_err("one work byte below candidate replay must reject preallocation");
    assert_eq!(error.resource_limit(), Some(DecodeLimit::WorkBytes));

    let prepared = prepare_theme_archive_rewrite(&source, write, options)
        .expect("depth retry should still prepare without allocation");
    let requirements = prepared.execution_requirements();
    let error = prepared
        .execute(
            RewriteExecutionLimits::exact(requirements).with_max_depth(requirements.max_depth - 1),
        )
        .expect_err("candidate nested references need the admitted depth");
    assert_eq!(error.resource_limit(), Some(DecodeLimit::Nesting));

    let prepared = prepare_theme_archive_rewrite(&source, write, options)
        .expect("exact retry should still prepare without allocation");
    let requirements = prepared.execution_requirements();
    let output = prepared
        .execute(RewriteExecutionLimits::exact(requirements))
        .expect("exact preadmitted limits should execute");
    assert_eq!(output.report().fields(), requirements.fields);
    assert_eq!(output.report().work_bytes(), requirements.work_bytes);
}

#[test]
fn template_width_is_admitted_before_measurement() {
    let templates = [ThemeReferenceSnapshot::new(1); 4];
    let options = DecodeOptions::for_source(&[0; 128]);
    for (options, expected) in [
        (options.with_max_fields(7), DecodeLimit::Fields),
        (options.with_max_work_bytes(87), DecodeLimit::WorkBytes),
        (
            options.with_max_retained_bytes(15),
            DecodeLimit::RetainedBytes,
        ),
        (
            options.with_max_scratch_bytes(15),
            DecodeLimit::ScratchBytes,
        ),
        (options.with_max_output_bytes(15), DecodeLimit::OutputBytes),
        (options.with_max_depth(1), DecodeLimit::Nesting),
    ] {
        let error = validate_reference_slice(&templates, options)
            .expect_err("width must be admitted without walking the templates");
        assert_eq!(error.resource_limit(), Some(expected));
    }
}

#[test]
fn encode_requirements_are_exact_before_output_allocation() {
    let super_bytes = [0x90, 0x01];
    let templates = [ThemeReferenceSnapshot::new(12)];
    let builder = ThemeArchiveBuilder::new()
        .with_super(&super_bytes)
        .with_templates(&templates)
        .with_uuid("oracle")
        .with_default_template_slide_node(ThemeReferenceSnapshot::new(14));
    let requirements = builder
        .encode_requirements(DecodeOptions::default())
        .expect("bounded measurement");
    let expected_length = requirements.output_bytes();
    let exact_options = requirements.exact_options();
    let below_options = exact_options.with_max_output_bytes(expected_length - 1);
    let public_output = builder
        .encode(exact_options)
        .expect("public encode wrapper");
    let output = requirements.encode().expect("exact measured limits");
    assert_eq!(output.len(), expected_length);
    assert_eq!(public_output, output);

    let error = builder
        .encode_requirements(below_options)
        .expect_err("one output byte below the measured archive must fail");
    assert_eq!(error.resource_limit(), Some(DecodeLimit::OutputBytes));
}

#[test]
fn native_schema_oracle_matches_selected_outer_fields() -> Result<(), Box<dyn std::error::Error>> {
    use buffa::Message as _;
    use litchi_iwa_protos::{kn, tsp, tss};

    let native = kn::ThemeArchive {
        super_: tss::ThemeArchive::default(),
        templates: vec![tsp::Reference {
            identifier: 12,
            deprecated_type: Some(7),
            deprecated_is_external: Some(false),
        }],
        uuid: Some("oracle".to_owned()),
        classic_theme_records: Vec::new(),
        default_template_slide_node: Some(tsp::Reference {
            identifier: 14,
            deprecated_type: None,
            deprecated_is_external: None,
        }),
        default_template_slide_node_reference: None,
        default_template_slide_node_is_our_best_guess: Some(true),
        custom_effect_timing_curves: Vec::new(),
        live_video_source_collection: Some(tsp::Reference {
            identifier: 16,
            deprecated_type: None,
            deprecated_is_external: None,
        }),
        motion_background_style_presets: Vec::new(),
    };
    let mut source = length_field(THEME_SUPER_FIELD, &[0x90, 0x01]);
    let mut template = ref_payload(12);
    template.extend(varint_field(REFERENCE_DEPRECATED_TYPE_FIELD, 7));
    source.extend(length_field(THEME_TEMPLATES_FIELD, &template));
    source.extend(length_field(THEME_UUID_FIELD, b"oracle"));
    source.extend(length_field(THEME_DEFAULT_TEMPLATE_FIELD, &ref_payload(14)));
    source.extend(varint_field(THEME_DEFAULT_TEMPLATE_GUESS_FIELD, 1));
    source.extend(length_field(THEME_LIVE_VIDEO_FIELD, &ref_payload(16)));
    let snapshot = decode_theme_archive(&source, DecodeOptions::for_source(&source))?;
    let native_bytes = native.encode_to_vec();
    let _ = kn::ThemeArchive::decode_from_slice(native_bytes.as_slice())?;
    assert_eq!(snapshot.uuid(), native.uuid.as_deref());
    assert_eq!(
        snapshot
            .templates()
            .map(|value| value.identifier)
            .collect::<Vec<_>>(),
        [12]
    );
    assert_eq!(
        snapshot
            .default_template_slide_node()
            .map(|value| value.identifier),
        Some(14)
    );
    assert_eq!(
        snapshot
            .live_video_source_collection()
            .map(|value| value.identifier),
        Some(16)
    );
    Ok(())
}

#[test]
fn zero_reference_identifier_is_a_typed_error() {
    assert!(ThemeReferenceSnapshot::new(0).encode().is_err());
    assert!(!ThemeReferenceSnapshot::new(7).encode().unwrap().is_empty());
}
