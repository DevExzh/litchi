use super::*;
use buffa::Message as _;
use litchi_iwa_protos::{tsp, tss, tswp};

fn reference(identifier: u64) -> tsp::Reference {
    tsp::Reference {
        identifier,
        deprecated_type: None,
        deprecated_is_external: None,
    }
}

fn field(number: u32, payload: &[u8]) -> Vec<u8> {
    let mut output = Vec::new();
    append_raw_field(&mut output, number, payload);
    output
}

fn theme_source() -> Vec<u8> {
    let base = tss::ThemeArchive {
        legacy_stylesheet: Some(reference(11)),
        theme_identifier: Some("bounded-theme".to_owned()),
        document_stylesheet: Some(reference(12)),
        old_uuids_for_preset_replacements: vec![tsp::Uuid {
            lower: 101,
            upper: 102,
        }],
        new_uuids_for_preset_replacements: vec![tsp::Uuid {
            lower: 201,
            upper: 202,
        }],
        color_presets: vec![tsp::Color {
            model: 1,
            r: Some(1.0),
            g: Some(0.5),
            b: Some(0.0),
            rgbspace: Some(1),
            a: Some(1.0),
            c: None,
            m: None,
            y: None,
            k: None,
            w: None,
        }],
    }
    .encode_to_vec();
    let text = tswp::ThemePresetsArchive {
        list_style_presets: vec![reference(21)],
        ..Default::default()
    }
    .encode_to_vec();
    let mut inner = base;
    inner.extend(field(TEXT_PRESETS_FIELD, &text));
    inner.extend(field(APPLICATION_PRESETS_FIELD, b""));
    let mut inner_with_unknown = inner;
    inner_with_unknown.extend(field(333, b"base-unknown"));
    let mut wrapper = field(THEME_SUPER_FIELD, &inner_with_unknown);
    wrapper.extend(field(77, b"wrapper-unknown"));
    wrapper
}

#[test]
fn differential_base_and_extension_projection_matches_native() {
    let source = theme_source();
    let decoded =
        decode_theme_archive(&source, DecodeOptions::for_source(&source)).expect("theme decode");
    let inner = decoded.theme_raw();
    let native_base = tss::ThemeArchive::decode_from_slice(inner).expect("native base decode");
    assert_eq!(
        decoded.theme_identifier(),
        native_base.theme_identifier.as_deref()
    );
    let reference_payload = native_base
        .legacy_stylesheet
        .as_ref()
        .map(|value| value.encode_to_vec());
    assert_eq!(decoded.legacy_stylesheet(), reference_payload.as_deref());
    assert_eq!(
        decoded.text_presets(),
        Some(field_payload(inner, TEXT_PRESETS_FIELD))
    );
    assert_eq!(
        decoded
            .extension_references(ThemeExtension::Text, 1)
            .collect::<Vec<_>>(),
        vec![ThemeReferenceSnapshot {
            identifier: 21,
            deprecated_type: None,
            deprecated_is_external: None,
        }]
    );
    assert_eq!(decoded.old_uuid_payloads().count(), 1);
    assert_eq!(decoded.new_uuid_payloads().count(), 1);
    assert_eq!(decoded.color_preset_payloads().count(), 1);
    assert_eq!(decoded.application_presets(), Some(&[][..]));
}

#[test]
fn typed_reference_list_rewrite_preserves_complex_and_unknown_extension_fields() {
    let source = theme_source();
    let decoded =
        decode_theme_archive(&source, DecodeOptions::for_source(&source)).expect("theme decode");
    let mut text = decoded.text_presets().expect("text extension").to_vec();
    text.extend(field(77, b"future-text"));
    let references = [
        ThemeReferenceSnapshot::new(88),
        ThemeReferenceSnapshot {
            identifier: 89,
            deprecated_type: Some(-7),
            deprecated_is_external: Some(true),
        },
    ];
    let rewritten = rewrite_theme_extension_reference_list(
        &text,
        ThemeExtension::Text,
        1,
        &references,
        DecodeOptions::for_source(&text)
            .with_max_output_bytes(256)
            .with_max_scratch_bytes(256)
            .with_max_retained_bytes(512),
    )
    .expect("reference list rewrite");
    assert_eq!(
        ReferenceFields::new(&rewritten, 1).collect::<Vec<_>>(),
        references.to_vec()
    );
    assert_eq!(
        RawFields::new(&rewritten, RawFieldScope::Base).collect::<Vec<_>>(),
        vec![field(77, b"future-text").as_slice()]
    );
}

#[test]
fn typed_reference_list_rewrite_preserves_unknown_nested_reference_fields() {
    let mut first_reference = ThemeReferenceSnapshot::new(88).encode().unwrap();
    first_reference.extend(field(77, b"removed-reference-future"));
    let mut retained_reference = ThemeReferenceSnapshot::new(89).encode().unwrap();
    retained_reference.extend(field(78, b"retained-reference-future"));
    let source = [
        field(1, &first_reference),
        field(1, &retained_reference),
        field(79, b"future-extension"),
    ]
    .concat();

    let rewritten = rewrite_theme_extension_reference_list(
        &source,
        ThemeExtension::Text,
        1,
        &[ThemeReferenceSnapshot::new(89)],
        DecodeOptions::for_source(&source)
            .with_max_output_bytes(512)
            .with_max_scratch_bytes(512)
            .with_max_retained_bytes(1024),
    )
    .expect("reference list rewrite");

    assert!(
        rewritten
            .windows(field(1, &retained_reference).len())
            .any(|window| window == field(1, &retained_reference).as_slice())
    );
    assert!(
        rewritten
            .windows(field(78, b"retained-reference-future").len())
            .any(|window| window == field(78, b"retained-reference-future").as_slice())
    );
    assert!(
        rewritten
            .windows(field(79, b"future-extension").len())
            .any(|window| window == field(79, b"future-extension").as_slice())
    );
    assert_eq!(
        ReferenceFields::new(&rewritten, 1).collect::<Vec<_>>(),
        vec![ThemeReferenceSnapshot::new(89)]
    );
}

#[test]
fn typed_reference_list_rewrite_preserves_unknown_nested_fields_after_reorder() {
    let mut first_reference = ThemeReferenceSnapshot::new(88).encode().unwrap();
    first_reference.extend(field(77, b"first-reference-future"));
    let mut second_reference = ThemeReferenceSnapshot::new(89).encode().unwrap();
    second_reference.extend(field(78, b"second-reference-future"));
    let source = [field(1, &first_reference), field(1, &second_reference)].concat();

    let rewritten = rewrite_theme_extension_reference_list(
        &source,
        ThemeExtension::Text,
        1,
        &[
            ThemeReferenceSnapshot::new(89),
            ThemeReferenceSnapshot::new(88),
        ],
        DecodeOptions::for_source(&source)
            .with_max_output_bytes(512)
            .with_max_scratch_bytes(512)
            .with_max_retained_bytes(1024),
    )
    .expect("reference list reorder");

    assert_eq!(
        ReferenceFields::new(&rewritten, 1).collect::<Vec<_>>(),
        vec![
            ThemeReferenceSnapshot::new(89),
            ThemeReferenceSnapshot::new(88),
        ]
    );
    let expected = [field(1, &second_reference), field(1, &first_reference)].concat();
    assert_eq!(rewritten, expected);
}

#[test]
fn typed_reference_list_rewrite_precharges_final_emission_walk() {
    let mut first_reference = ThemeReferenceSnapshot::new(88).encode().unwrap();
    first_reference.extend(field(77, b"first-reference-future"));
    let mut second_reference = ThemeReferenceSnapshot::new(89).encode().unwrap();
    second_reference.extend(field(78, b"second-reference-future"));
    let source = [field(1, &first_reference), field(1, &second_reference)].concat();
    let references = [
        ThemeReferenceSnapshot::new(89),
        ThemeReferenceSnapshot::new(88),
    ];
    let options = DecodeOptions::for_source(&source)
        .with_max_output_bytes(512)
        .with_max_scratch_bytes(512)
        .with_max_retained_bytes(1024)
        .with_max_work_bytes(1);
    assert_eq!(
        rewrite_theme_extension_reference_list(
            &source,
            ThemeExtension::Text,
            1,
            &references,
            options,
        )
        .expect_err("final extension emission walk must be admitted")
        .resource_limit(),
        Some(DecodeLimit::WorkBytes)
    );
}

#[test]
fn unknown_fields_and_noop_rewrite_are_byte_exact() {
    let source = theme_source();
    let decoded =
        decode_theme_archive(&source, DecodeOptions::for_source(&source)).expect("theme decode");
    assert_eq!(
        decoded.unknown_wrapper_fields().collect::<Vec<_>>(),
        vec![field(77, b"wrapper-unknown").as_slice()]
    );
    assert_eq!(
        decoded.unknown_base_fields().collect::<Vec<_>>(),
        vec![field(333, b"base-unknown").as_slice()]
    );
    let output = rewrite_theme_archive(
        &source,
        ThemeArchiveWrite::new(),
        DecodeOptions::for_source(&source),
    )
    .expect("no-op rewrite");
    assert_eq!(output, source);
}

#[test]
fn extension_rewrite_preserves_other_families_and_unknowns() {
    let source = theme_source();
    let replacement = tswp::ThemePresetsArchive {
        paragraph_style_presets: vec![reference(88)],
        ..Default::default()
    }
    .encode_to_vec();
    let write = ThemeArchiveWrite::new().with_text_presets(&replacement);
    let output = rewrite_theme_archive(&source, write, DecodeOptions::for_source(&source))
        .expect("extension rewrite");
    let decoded = decode_theme_archive(&output, DecodeOptions::for_source(&output))
        .expect("rewritten decode");
    assert_eq!(decoded.text_presets(), Some(replacement.as_slice()));
    assert_eq!(decoded.application_presets(), Some(&[][..]));
    assert_eq!(
        decoded.unknown_wrapper_fields().collect::<Vec<_>>(),
        vec![field(77, b"wrapper-unknown").as_slice()]
    );
    assert_eq!(
        decoded.unknown_base_fields().collect::<Vec<_>>(),
        vec![field(333, b"base-unknown").as_slice()]
    );
}

#[test]
fn archive_reference_list_write_is_source_preserving_and_single_candidate() {
    let source = theme_source();
    let mut reference_payload = ThemeReferenceSnapshot::new(21).encode().unwrap();
    reference_payload.extend(field(88, b"future-reference"));
    let text = field(1, &reference_payload);
    let source = rewrite_theme_archive(
        &source,
        ThemeArchiveWrite::new().with_text_presets(&text),
        DecodeOptions::for_source(&source),
    )
    .expect("install source reference");

    let references = [ThemeReferenceSnapshot::new(21)];
    let unchanged = rewrite_theme_archive(
        &source,
        ThemeArchiveWrite::new().with_reference_list(ThemeExtension::Text, 1, &references),
        DecodeOptions::for_source(&source),
    )
    .expect("source-preserving reference write");
    assert_eq!(unchanged, source);
    assert!(
        unchanged
            .windows(field(88, b"future-reference").len())
            .any(|window| window == field(88, b"future-reference").as_slice())
    );

    let changed_references = [ThemeReferenceSnapshot::new(22)];
    let changed = rewrite_theme_archive(
        &source,
        ThemeArchiveWrite::new().with_reference_list(ThemeExtension::Text, 1, &changed_references),
        DecodeOptions::for_source(&source),
    )
    .expect("changed reference write");
    let changed_snapshot =
        decode_theme_archive(&changed, DecodeOptions::for_source(&changed)).expect("readback");
    assert_eq!(
        changed_snapshot
            .extension_references(ThemeExtension::Text, 1)
            .collect::<Vec<_>>(),
        changed_references.to_vec()
    );
    assert!(
        !changed
            .windows(field(88, b"future-reference").len())
            .any(|window| window == field(88, b"future-reference").as_slice())
    );
}

#[test]
fn archive_reference_list_exact_noop_reports_unchanged() {
    let source = theme_source();
    let references = [ThemeReferenceSnapshot::new(21)];
    let (snapshot, report) =
        decode_theme_archive_with_report(&source, DecodeOptions::for_source(&source))
            .expect("source comparison report");
    let (matches, comparison_report) = theme_reference_list_matches_with_report(
        snapshot,
        ThemeExtension::Text,
        1,
        &references,
        DecodeOptions::for_source(&source),
        report,
    )
    .expect("bounded source comparison");
    assert!(matches);
    assert!(comparison_report.work_bytes() > report.work_bytes());
    let (unchanged, report) = rewrite_theme_archive_with_report(
        &source,
        ThemeArchiveWrite::new().with_reference_list(ThemeExtension::Text, 1, &references),
        DecodeOptions::for_source(&source),
    )
    .expect("source-preserving reference report");
    assert_eq!(unchanged, source);
    assert!(!report.changed());

    let changed_references = [ThemeReferenceSnapshot::new(22)];
    let (_, changed_report) = rewrite_theme_archive_with_report(
        &source,
        ThemeArchiveWrite::new().with_reference_list(ThemeExtension::Text, 1, &changed_references),
        DecodeOptions::for_source(&source),
    )
    .expect("changed reference report");
    assert!(changed_report.changed());
}

#[test]
fn source_bound_reports_reject_same_length_foreign_sources() {
    let source = theme_source();
    let mut foreign = source.clone();
    let identifier_byte = foreign
        .iter()
        .position(|byte| *byte == b'b')
        .expect("theme fixture identifier");
    foreign[identifier_byte] = b'c';
    assert_eq!(foreign.len(), source.len());

    let (_, report) = decode_theme_archive_with_report(&source, DecodeOptions::for_source(&source))
        .expect("source report");
    let foreign_snapshot = decode_theme_archive(&foreign, DecodeOptions::for_source(&foreign))
        .expect("same-shaped foreign source");
    let error = admit_theme_archive_copy(&foreign, report, DecodeOptions::for_source(&foreign))
        .expect_err("copy admission must authenticate the source region");
    assert!(
        matches!(error.kind(), DecodeErrorKind::InvalidFormat(message) if message.contains("does not belong"))
    );

    let error = theme_reference_list_matches_with_report(
        foreign_snapshot,
        ThemeExtension::Text,
        1,
        &[ThemeReferenceSnapshot::new(21)],
        DecodeOptions::for_source(&foreign),
        report,
    )
    .expect_err("reference comparison must authenticate the source region");
    assert!(
        matches!(error.kind(), DecodeErrorKind::InvalidFormat(message) if message.contains("does not belong"))
    );

    let error = prepare_theme_archive_rewrite_with_prior_report(
        &foreign,
        ThemeArchiveWrite::new(),
        DecodeOptions::for_source(&foreign),
        Some(report),
    )
    .expect_err("rewrite preparation must authenticate the source region");
    assert!(
        matches!(error.kind(), DecodeErrorKind::InvalidFormat(message) if message.contains("does not belong"))
    );
}

#[test]
fn archive_reference_reorder_duplicates_precharge_every_emission_walk() {
    let base = theme_source();
    let mut first = ThemeReferenceSnapshot::new(88).encode().unwrap();
    first.extend(field(77, b"first-reference-future"));
    let mut second = ThemeReferenceSnapshot::new(89).encode().unwrap();
    second.extend(field(78, b"second-reference-future"));
    let text = [field(1, &first), field(1, &second), field(1, &first)].concat();
    let source = rewrite_theme_archive(
        &base,
        ThemeArchiveWrite::new().with_text_presets(&text),
        DecodeOptions::for_source(&base),
    )
    .expect("install duplicate reference source");

    let references = [
        ThemeReferenceSnapshot::new(89),
        ThemeReferenceSnapshot::new(88),
        ThemeReferenceSnapshot::new(88),
    ];
    let write = ThemeArchiveWrite::new().with_reference_list(ThemeExtension::Text, 1, &references);
    let generous = DecodeOptions::for_source(&source)
        .with_max_fields(1_000_000)
        .with_max_work_bytes(1_000_000)
        .with_max_output_bytes(1_000_000)
        .with_max_retained_bytes(2_000_000)
        .with_max_scratch_bytes(1_000_000);
    let prepared =
        prepare_theme_archive_rewrite(&source, write, generous).expect("prepare duplicate reorder");
    let requirements = prepared.execution_requirements();
    let output = prepared
        .execute(RewriteExecutionLimits::exact(requirements))
        .expect("emit duplicate reorder")
        .into_bytes();
    let expected_text = [field(1, &second), field(1, &first), field(1, &first)].concat();
    let decoded = decode_theme_archive(&output, DecodeOptions::for_source(&output))
        .expect("read reordered duplicate output");
    assert_eq!(decoded.text_presets(), Some(expected_text.as_slice()));

    let tight = generous.with_max_work_bytes(requirements.work_bytes.saturating_sub(1));
    assert_eq!(
        prepare_theme_archive_rewrite(&source, write, tight)
            .expect_err("reorder matcher work must be precharged")
            .resource_limit(),
        Some(DecodeLimit::WorkBytes)
    );
}

#[test]
fn admitted_copy_charges_source_report_and_owned_bytes() {
    let source = theme_source();
    let generous = DecodeOptions::for_source(&source);
    let (_, report) = decode_theme_archive_with_report(&source, generous).expect("source report");

    let work_limited = generous.with_max_work_bytes(report.work_bytes());
    assert_eq!(
        admit_theme_archive_copy(&source, report, work_limited)
            .expect_err("copy work must be aggregate")
            .resource_limit(),
        Some(DecodeLimit::WorkBytes)
    );

    let scratch_limited = generous.with_max_scratch_bytes(source.len().saturating_sub(1));
    assert_eq!(
        admit_theme_archive_copy(&source, report, scratch_limited)
            .expect_err("copy scratch must be admitted")
            .resource_limit(),
        Some(DecodeLimit::ScratchBytes)
    );

    let retained_limited = generous.with_max_retained_bytes(source.len());
    assert_eq!(
        admit_theme_archive_copy(&source, report, retained_limited)
            .expect_err("copy retained bytes must include source")
            .resource_limit(),
        Some(DecodeLimit::RetainedBytes)
    );

    assert_eq!(
        admit_theme_archive_copy(&source, report, generous).expect("admitted copy"),
        source
    );
}

#[test]
fn reference_projection_uses_decode_and_projection_ledger() {
    let source = theme_source();
    let route = [ThemeExtension::Text];
    let generous = DecodeOptions::for_source(&source);
    let (_, report) = decode_theme_archive_with_report(&source, generous).expect("source report");
    let references =
        project_theme_references(&source, &route, |_| (ThemeExtension::Text, 1), generous)
            .expect("reference projection");
    assert_eq!(references, vec![ThemeReferenceSnapshot::new(21)]);

    let work_limited = generous.with_max_work_bytes(report.work_bytes());
    assert_eq!(
        project_theme_references(&source, &route, |_| (ThemeExtension::Text, 1), work_limited)
            .expect_err("projection traversal must share work budget")
            .resource_limit(),
        Some(DecodeLimit::WorkBytes)
    );

    let scratch_limited =
        generous.with_max_scratch_bytes(size_of::<ThemeReferenceSnapshot>().saturating_sub(1));
    assert_eq!(
        project_theme_references(
            &source,
            &route,
            |_| (ThemeExtension::Text, 1),
            scratch_limited,
        )
        .expect_err("projection vector must be scratch admitted")
        .resource_limit(),
        Some(DecodeLimit::ScratchBytes)
    );

    assert_eq!(
        first_theme_reference(&source, ThemeExtension::Text, 1, generous,)
            .expect("first reference projection"),
        Some(ThemeReferenceSnapshot::new(21))
    );
}

#[test]
fn prior_decode_report_is_debited_before_reference_candidate_allocation() {
    let source = theme_source();
    let references = [ThemeReferenceSnapshot::new(22)];
    let write = ThemeArchiveWrite::new().with_reference_list(ThemeExtension::Text, 1, &references);
    let generous = DecodeOptions::for_source(&source)
        .with_max_fields(source.len().saturating_mul(64))
        .with_max_work_bytes(source.len().saturating_mul(256));
    let (_, prior_report) =
        decode_theme_archive_with_report(&source, generous).expect("source report");
    let prepared = prepare_theme_archive_rewrite_with_prior_report(
        &source,
        write,
        generous,
        Some(prior_report),
    )
    .expect("prepared rewrite");
    let requirements = prepared.execution_requirements();
    let error = prepare_theme_archive_rewrite_with_prior_report(
        &source,
        write,
        generous.with_max_fields(requirements.fields.saturating_sub(1)),
        Some(prior_report),
    )
    .expect_err("prior source pass must consume aggregate field budget");
    assert_eq!(error.resource_limit(), Some(DecodeLimit::Fields));
}

#[test]
fn malformed_duplicate_and_wrong_wire_inputs_fail_closed() {
    let duplicate_wrapper = [field(1, &[]), field(1, &[])].concat();
    let error = decode_theme_archive(
        &duplicate_wrapper,
        DecodeOptions::for_source(&duplicate_wrapper),
    )
    .expect_err("duplicate wrapper");
    assert_eq!(
        error.duplicate_singular_field(),
        Some("TSS.ThemeArchive wrapper super")
    );

    let extension_a = field(DRAWING_PRESETS_FIELD, b"");
    let extension_b = field(DRAWING_PRESETS_FIELD, b"");
    let duplicate_inner = [extension_a, extension_b].concat();
    let duplicate_extension = field(THEME_SUPER_FIELD, &duplicate_inner);
    let error = decode_theme_archive(
        &duplicate_extension,
        DecodeOptions::for_source(&duplicate_extension),
    )
    .expect_err("duplicate extension");
    assert_eq!(
        error.duplicate_singular_field(),
        Some("TSS.ThemeArchive extension field 100")
    );

    let wrong_wire = {
        let mut value = Vec::new();
        push_varint(0x08, &mut value);
        push_varint(1, &mut value);
        value
    };
    let error = decode_theme_archive(&wrong_wire, DecodeOptions::for_source(&wrong_wire))
        .expect_err("wrong wrapper wire");
    assert!(matches!(error.kind(), DecodeErrorKind::InvalidFormat(_)));

    let malformed_reference = {
        let extension = field(1, &[]);
        let inner = field(TEXT_PRESETS_FIELD, &extension);
        field(THEME_SUPER_FIELD, &inner)
    };
    let error = decode_theme_archive(
        &malformed_reference,
        DecodeOptions::for_source(&malformed_reference),
    )
    .expect_err("missing preset reference identifier");
    assert_eq!(
        error.missing_required_field(),
        Some("TSP.Reference.identifier")
    );

    let duplicate_required_reference_payload = [0x08, 0x01, 0x08, 0x02];
    let duplicate_required_reference = {
        let extension = field(1, &duplicate_required_reference_payload);
        let inner = field(TEXT_PRESETS_FIELD, &extension);
        field(THEME_SUPER_FIELD, &inner)
    };
    let error = decode_theme_archive(
        &duplicate_required_reference,
        DecodeOptions::for_source(&duplicate_required_reference),
    )
    .expect_err("duplicate required preset reference field");
    assert_eq!(
        error.duplicate_singular_field(),
        Some("TSP.Reference.identifier")
    );

    let duplicate_optional_reference_payload = [0x08, 0x01, 0x10, 0x02, 0x10, 0x03];
    let duplicate_optional_reference = {
        let extension = field(1, &duplicate_optional_reference_payload);
        let inner = field(TEXT_PRESETS_FIELD, &extension);
        field(THEME_SUPER_FIELD, &inner)
    };
    let error = decode_theme_archive(
        &duplicate_optional_reference,
        DecodeOptions::for_source(&duplicate_optional_reference),
    )
    .expect_err("duplicate optional preset reference field");
    assert_eq!(
        error.duplicate_singular_field(),
        Some("TSP.Reference.deprecated_type")
    );

    // A non-canonical tag/length varint must not be silently rewritten
    // into a canonical no-op candidate.  The strict pass rejects it
    // before either the Buffa projection or rewrite emitter runs.
    let noncanonical_wrapper = [0x8a, 0x00, 0x84, 0x00, 0x0a, 0x02, 0x08, 0x01];
    let error = decode_theme_archive(
        &noncanonical_wrapper,
        DecodeOptions::for_source(&noncanonical_wrapper),
    )
    .expect_err("non-canonical wrapper varints");
    assert_eq!(
        error.noncanonical_reason(),
        Some("protobuf varint is not canonically encoded")
    );
    let error = rewrite_theme_archive(
        &noncanonical_wrapper,
        ThemeArchiveWrite::new(),
        DecodeOptions::for_source(&noncanonical_wrapper),
    )
    .expect_err("non-canonical no-op rewrite");
    assert_eq!(
        error.noncanonical_reason(),
        Some("protobuf varint is not canonically encoded")
    );
}

#[test]
fn reference_ids_and_known_scalars_are_strictly_admitted() {
    let reference = field(TEXT_PRESETS_FIELD, &field(1, &[0x08, 0x00]));
    let zero_id = field(THEME_SUPER_FIELD, &reference);
    let error = decode_theme_archive(&zero_id, DecodeOptions::for_source(&zero_id))
        .expect_err("zero native identifiers must be rejected");
    assert!(
        matches!(error.kind(), DecodeErrorKind::InvalidFormat(message) if message.contains("non-zero"))
    );

    let zero_rewrite = [ThemeReferenceSnapshot::new(0)];
    let source = theme_source();
    let error = prepare_theme_archive_rewrite(
        &source,
        ThemeArchiveWrite::new().with_reference_list(ThemeExtension::Text, 1, &zero_rewrite),
        DecodeOptions::for_source(&source),
    )
    .expect_err("zero native identifiers must be rejected before rewrite allocation");
    assert!(
        matches!(error.kind(), DecodeErrorKind::InvalidFormat(message) if message.contains("non-zero"))
    );

    let bool_two_payload = [0x08, 0x01, 0x18, 0x02];
    let bool_two = field(
        THEME_SUPER_FIELD,
        &field(TEXT_PRESETS_FIELD, &field(1, &bool_two_payload)),
    );
    let error = decode_theme_archive(&bool_two, DecodeOptions::for_source(&bool_two))
        .expect_err("boolean values other than zero or one must be rejected");
    assert_eq!(
        error.noncanonical_reason(),
        Some("TSP.Reference.deprecated_is_external bool scalar is not zero or one")
    );

    let int32_noncanonical = [0x08, 0x01, 0x10, 0x80, 0x80, 0x80, 0x80, 0x08];
    let int32_source = field(
        THEME_SUPER_FIELD,
        &field(TEXT_PRESETS_FIELD, &field(1, &int32_noncanonical)),
    );
    let error = decode_theme_archive(&int32_source, DecodeOptions::for_source(&int32_source))
        .expect_err("int32 values must use sign-extended canonical encoding");
    assert_eq!(
        error.noncanonical_reason(),
        Some("TSP.Reference.deprecated_type is not a sign-extended int32")
    );

    let color_noncanonical = [0x08, 0x80, 0x80, 0x80, 0x80, 0x08];
    let color_source = field(
        THEME_SUPER_FIELD,
        &field(COLOR_PRESETS_FIELD, &color_noncanonical),
    );
    let error = decode_theme_archive(&color_source, DecodeOptions::for_source(&color_source))
        .expect_err("color enum scalars must use canonical int32 encoding");
    assert_eq!(
        error.noncanonical_reason(),
        Some("TSP.Color.model is not a sign-extended int32")
    );
}

#[test]
fn finite_limits_precharge_decode_and_rewrite() {
    let source = theme_source();
    let options = DecodeOptions::for_source(&source).with_max_message_bytes(source.len() - 1);
    let error = decode_theme_archive(&source, options).expect_err("input limit");
    assert_eq!(error.resource_limit(), Some(DecodeLimit::InputBytes));

    let options = DecodeOptions::for_source(&source).with_max_fields(1);
    let error = decode_theme_archive(&source, options).expect_err("field limit");
    assert_eq!(error.resource_limit(), Some(DecodeLimit::Fields));

    let replacement = vec![0x0a, 0x01, 0x08, 0x01];
    let write = ThemeArchiveWrite::new().with_text_presets(&replacement);
    let options = DecodeOptions::for_source(&source).with_max_output_bytes(1);
    let error =
        prepare_theme_archive_rewrite(&source, write, options).expect_err("rewrite output limit");
    assert_eq!(error.resource_limit(), Some(DecodeLimit::OutputBytes));

    let prepared = prepare_theme_archive_rewrite(
        &source,
        ThemeArchiveWrite::new(),
        DecodeOptions::for_source(&source),
    )
    .expect("prepare exact rewrite");
    let requirements = prepared.execution_requirements();
    let error = prepared
        .execute(
            RewriteExecutionLimits::exact(requirements)
                .with_fields(requirements.fields.saturating_sub(1)),
        )
        .expect_err("field precharge");
    assert_eq!(error.resource_limit(), Some(DecodeLimit::Fields));

    let prepared = prepare_theme_archive_rewrite(
        &source,
        ThemeArchiveWrite::new(),
        DecodeOptions::for_source(&source),
    )
    .expect("prepare exact work rewrite");
    let requirements = prepared.execution_requirements();
    let error = prepared
        .execute(
            RewriteExecutionLimits::exact(requirements)
                .with_work_bytes(requirements.work_bytes.saturating_sub(1)),
        )
        .expect_err("work precharge");
    assert_eq!(error.resource_limit(), Some(DecodeLimit::WorkBytes));
}

#[test]
fn builder_validates_repeated_records_and_unknown_fields_before_allocation() {
    let legacy = reference(31).encode_to_vec();
    let document = reference(32).encode_to_vec();
    let old_uuid = tsp::Uuid {
        lower: 41,
        upper: 42,
    }
    .encode_to_vec();
    let new_uuid = tsp::Uuid {
        lower: 51,
        upper: 52,
    }
    .encode_to_vec();
    let color = tsp::Color {
        model: 1,
        r: Some(1.0),
        g: Some(0.25),
        b: Some(0.5),
        rgbspace: Some(1),
        a: None,
        c: None,
        m: None,
        y: None,
        k: None,
        w: None,
    }
    .encode_to_vec();
    let text = tswp::ThemePresetsArchive {
        list_style_presets: vec![reference(61)],
        ..Default::default()
    }
    .encode_to_vec();
    let base_unknown = field(333, b"base-builder-unknown");
    let wrapper_unknown = field(777, b"wrapper-builder-unknown");
    let old_uuids = [old_uuid.as_slice()];
    let new_uuids = [new_uuid.as_slice()];
    let colors = [color.as_slice()];
    let unknown_base = [base_unknown.as_slice()];
    let unknown_wrapper = [wrapper_unknown.as_slice()];
    let options = DecodeOptions::new(4096, 4096, 65_536, 16)
        .with_max_output_bytes(4096)
        .with_max_retained_bytes(8192)
        .with_max_scratch_bytes(4096);
    let output = ThemeArchiveBuilder::new()
        .with_legacy_stylesheet(&legacy)
        .with_theme_identifier("fresh-theme")
        .with_document_stylesheet(&document)
        .with_old_uuid_payloads(&old_uuids)
        .with_new_uuid_payloads(&new_uuids)
        .with_color_preset_payloads(&colors)
        .with_text_presets(&text)
        .with_unknown_base_fields(&unknown_base)
        .with_unknown_wrapper_fields(&unknown_wrapper)
        .encode(options)
        .expect("fresh theme builder");
    let decoded = decode_theme_archive(&output, DecodeOptions::for_source(&output))
        .expect("decode fresh theme");
    assert_eq!(decoded.theme_identifier(), Some("fresh-theme"));
    assert_eq!(decoded.legacy_stylesheet(), Some(legacy.as_slice()));
    assert_eq!(decoded.document_stylesheet(), Some(document.as_slice()));
    assert_eq!(decoded.old_uuid_payloads().count(), 1);
    assert_eq!(decoded.new_uuid_payloads().count(), 1);
    assert_eq!(decoded.color_preset_payloads().count(), 1);
    assert_eq!(decoded.text_presets(), Some(text.as_slice()));
    assert_eq!(
        decoded.unknown_base_fields().collect::<Vec<_>>(),
        vec![base_unknown.as_slice()]
    );
    assert_eq!(
        decoded.unknown_wrapper_fields().collect::<Vec<_>>(),
        vec![wrapper_unknown.as_slice()]
    );

    let error = ThemeArchiveBuilder::new()
        .with_legacy_stylesheet(&[0x08, 0x01, 0x08, 0x02])
        .encode(options)
        .expect_err("duplicate builder reference");
    assert_eq!(
        error.duplicate_singular_field(),
        Some("TSP.Reference.identifier")
    );
    let error = ThemeArchiveBuilder::new()
        .with_theme_identifier("too-small-for-output-policy")
        .encode(options.with_max_output_bytes(1))
        .expect_err("builder output precharge");
    assert_eq!(error.resource_limit(), Some(DecodeLimit::OutputBytes));
}

#[test]
fn rewrite_readback_keeps_explicit_deep_unknown_group_budget() {
    let mut nested = Vec::new();
    for _ in 0..12 {
        push_varint((333u64 << 3) | 3, &mut nested);
    }
    for _ in 0..12 {
        push_varint((333u64 << 3) | 4, &mut nested);
    }
    // Keep groups directly in the base message. A length-delimited
    // unknown field would keep their bytes opaque and never test depth.
    let source = field(THEME_SUPER_FIELD, &nested);
    let options = DecodeOptions::new(4096, 4096, 65_536, 16)
        .with_max_output_bytes(4096)
        .with_max_retained_bytes(8192)
        .with_max_scratch_bytes(4096);
    let decoded = decode_theme_archive(&source, options).expect("deep theme decode");
    assert_eq!(decoded.unknown_base_fields().count(), 1);
    let output = rewrite_theme_archive(&source, ThemeArchiveWrite::new(), options)
        .expect("deep no-op rewrite");
    assert_eq!(output, source);
}

#[test]
fn builder_rejects_deep_unknown_groups_before_reaching_malformed_tail() {
    let mut nested = Vec::new();
    for _ in 0..512 {
        push_varint((333u64 << 3) | 3, &mut nested);
    }
    // Deliberately unterminated: an unbounded preliminary traversal
    // would report malformed framing before consulting the depth budget.
    let unknown = [nested.as_slice()];
    let options = DecodeOptions::new(4096, 4096, 65_536, 4)
        .with_max_output_bytes(4096)
        .with_max_retained_bytes(8192)
        .with_max_scratch_bytes(4096);
    let error = ThemeArchiveBuilder::new()
        .with_unknown_base_fields(&unknown)
        .encode(options)
        .expect_err("depth admission precedes traversal of the malformed tail");
    assert_eq!(error.resource_limit(), Some(DecodeLimit::Nesting));
    let error = ThemeArchiveBuilder::new()
        .with_unknown_wrapper_fields(&unknown)
        .encode(options.with_max_fields(1))
        .expect_err("field admission precedes traversal of the malformed tail");
    assert_eq!(error.resource_limit(), Some(DecodeLimit::Fields));
}

fn field_payload(source: &[u8], number: u32) -> &[u8] {
    let mut cursor = 0usize;
    while cursor < source.len() {
        let field = next_field(source, &mut cursor).expect("valid test field");
        if field.number == number {
            return &source[field.span.payload_start..field.span.payload_end];
        }
    }
    panic!("field {number} missing");
}

#[test]
fn zero_reference_identifier_is_a_typed_error() {
    assert!(ThemeReferenceSnapshot::new(0).encode().is_err());
    assert!(!ThemeReferenceSnapshot::new(7).encode().unwrap().is_empty());
}
