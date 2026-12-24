use super::*;

fn options(source: &[u8]) -> DecodeOptions {
    DecodeOptions::for_source(source).with_max_output_bytes(source.len().saturating_mul(4))
}
fn model(style: u64, unknown: bool) -> Vec<u8> {
    let mut nested = reference_payload(style);
    if unknown {
        nested.extend_from_slice(&[0x98, 0x03, 0x81, 0x80, 0x00]);
    }
    let mut source = length_field(MODEL_STYLE_FIELD, &nested);
    source.extend_from_slice(&length_field(
        MODEL_STYLE_PRESET_FIELD,
        &reference_payload(9),
    ));
    source
}
fn unknown_group() -> Vec<u8> {
    vec![0x13, 0x08, 0x00, 0x14]
}
fn style_registry_unknown_group() -> Vec<u8> {
    // Field 77 is outside both style-registry schemas. Keep a nested
    // canonical scalar in the group so the strict framing pass exercises
    // the complete unknown-group path without colliding with a known
    // reference field.
    vec![0xeb, 0x04, 0xf0, 0x04, 0x01, 0xec, 0x04]
}
fn style_preset(network: Option<u64>) -> Vec<u8> {
    let mut source = varint_field(STYLE_PRESET_INDEX_FIELD, 3);
    source.extend_from_slice(&length_field(
        STYLE_PRESET_IMAGE_FIELD,
        &reference_payload(4),
    ));
    if let Some(network) = network {
        source.extend_from_slice(&length_field(
            STYLE_PRESET_NETWORK_FIELD,
            &reference_payload(network),
        ));
    }
    source
}
fn style_network_references() -> Vec<u8> {
    let mut source = Vec::new();
    for field in STYLE_NETWORK_BODY_TEXT_FIELD..=STYLE_NETWORK_TABLE_STYLE_FIELD {
        source.extend_from_slice(&length_field(
            field,
            &reference_payload(u64::from(field) + 10),
        ));
    }
    source
}
fn style_network() -> Vec<u8> {
    let mut source = style_network_references();
    source.extend_from_slice(&varint_field(STYLE_NETWORK_PRESET_ID_FIELD, 7));
    source
}
fn identified(name: &[u8], style_identifier: u64) -> Vec<u8> {
    let mut entry = length_field(IDENTIFIED_IDENTIFIER_FIELD, name);
    entry.extend_from_slice(&length_field(
        IDENTIFIED_STYLE_FIELD,
        &reference_payload(style_identifier),
    ));
    entry
}
fn style(parent: Option<u64>, props: AppearanceOverrides) -> Vec<u8> {
    let mut super_ = Vec::new();
    if let Some(parent) = parent {
        super_.extend_from_slice(&length_field(
            STYLE_PARENT_FIELD,
            &reference_payload(parent),
        ));
    }
    super_.extend_from_slice(&bool_field(STYLE_VARIATION_FIELD, parent.is_some()));
    super_.extend_from_slice(&length_field(STYLE_STYLESHEET_FIELD, &reference_payload(8)));
    let mut root = length_field(STYLE_SUPER_FIELD, &super_);
    let properties = canonical_properties(props);
    root.extend_from_slice(&length_field(STYLE_PROPERTIES_FIELD, &properties));
    root
}

#[test]
fn table_style_preset_projection_is_borrowed_and_strict() {
    let mut source = style_registry_unknown_group();
    source.extend_from_slice(&style_preset(Some(17)));
    source.extend_from_slice(&style_registry_unknown_group());
    let (snapshot, report) =
        decode_table_style_preset_with_report(&source, options(&source)).unwrap();
    assert_eq!(snapshot.raw(), source.as_slice());
    assert_eq!(snapshot.style_network_identifier(), Some(17));
    assert_eq!(report.input_bytes(), source.len());
    assert!(report.fields() >= 7);

    let mut duplicate = source.clone();
    duplicate.extend_from_slice(&length_field(
        STYLE_PRESET_NETWORK_FIELD,
        &reference_payload(18),
    ));
    assert!(decode_table_style_preset(&duplicate, options(&duplicate)).is_err());

    let mut wrong_wire = style_preset(None);
    wrong_wire.extend_from_slice(&varint_field(STYLE_PRESET_NETWORK_FIELD, 17));
    assert!(decode_table_style_preset(&wrong_wire, options(&wrong_wire)).is_err());

    let noncanonical_index = vec![0x08, 0x80, 0x00];
    assert!(decode_table_style_preset(&noncanonical_index, options(&noncanonical_index)).is_err());
    let out_of_range_index = varint_field(STYLE_PRESET_INDEX_FIELD, 0x8000_0000);
    assert!(decode_table_style_preset(&out_of_range_index, options(&out_of_range_index)).is_err());

    let limited = options(&source).with_max_fields(report.fields().saturating_sub(1));
    let error = decode_table_style_preset(&source, limited).unwrap_err();
    assert!(matches!(
        error.resource_limit(),
        Some(DecodeLimit::Fields { .. })
    ));
}

#[test]
fn table_style_network_projection_requires_known_edges_and_limits() {
    let mut source = style_registry_unknown_group();
    source.extend_from_slice(&style_network());
    source.extend_from_slice(&style_registry_unknown_group());
    let (snapshot, report) =
        decode_table_style_network_with_report(&source, options(&source)).unwrap();
    assert_eq!(snapshot.raw(), source.as_slice());
    assert_eq!(snapshot.table_style_identifier(), 19);
    assert_eq!(report.input_bytes(), source.len());
    assert!(report.fields() >= 23);

    let mut duplicate = source.clone();
    duplicate.extend_from_slice(&length_field(
        STYLE_NETWORK_TABLE_STYLE_FIELD,
        &reference_payload(20),
    ));
    assert!(decode_table_style_network(&duplicate, options(&duplicate)).is_err());

    let mut wrong_wire = style_network();
    wrong_wire.extend_from_slice(&varint_field(STYLE_NETWORK_TABLE_STYLE_FIELD, 19));
    assert!(decode_table_style_network(&wrong_wire, options(&wrong_wire)).is_err());

    let mut missing = length_field(STYLE_NETWORK_TABLE_STYLE_FIELD, &reference_payload(19));
    missing.extend_from_slice(&varint_field(STYLE_NETWORK_PRESET_ID_FIELD, 7));
    assert!(decode_table_style_network(&missing, options(&missing)).is_err());

    let mut noncanonical = style_network();
    noncanonical.extend_from_slice(&[0x60, 0x80, 0x00]);
    assert!(decode_table_style_network(&noncanonical, options(&noncanonical)).is_err());

    let limited = options(&source).with_max_fields(report.fields().saturating_sub(1));
    let error = decode_table_style_network(&source, limited).unwrap_err();
    assert!(matches!(
        error.resource_limit(),
        Some(DecodeLimit::Fields { .. })
    ));
}

#[test]
fn model_zero_style_edge_uses_present_preset_compatibility() {
    let mut source = length_field(MODEL_STYLE_FIELD, &reference_payload(0));
    source.extend_from_slice(&length_field(
        MODEL_STYLE_PRESET_FIELD,
        &reference_payload(17),
    ));
    let snapshot = decode_table_model(&source, options(&source)).unwrap();
    assert_eq!(snapshot.style_identifier(), 0);
    assert_eq!(snapshot.style_preset_identifier(), Some(17));

    let missing = length_field(MODEL_STYLE_PRESET_FIELD, &reference_payload(17));
    assert!(decode_table_model(&missing, options(&missing)).is_err());
}

#[test]
fn model_style_rewrite_from_zero_materializes_fresh_style_and_inverts() {
    let mut style_reference = reference_payload(0);
    style_reference.extend_from_slice(&[0x98, 0x03, 0x81, 0x80, 0x00]);
    let mut source = length_field(MODEL_STYLE_FIELD, &style_reference);
    source.extend_from_slice(&length_field(
        MODEL_STYLE_PRESET_FIELD,
        &reference_payload(17),
    ));
    let before = decode_table_model(&source, options(&source)).unwrap();
    assert_eq!(before.style_identifier(), 0);
    assert_eq!(before.style_preset_identifier(), Some(17));

    let prepared = prepare_table_model_style_rewrite(&source, 0, 129, options(&source))
        .expect("present zero style edge is a valid rewrite source");
    let requirements = prepared.execution_requirements();
    let (candidate, report) = prepared.execute(requirements.exact_limits()).unwrap();
    assert_eq!(report.output_bytes(), candidate.len());
    assert_eq!(candidate.len(), source.len() + 1);
    assert!(
        candidate
            .windows(5)
            .any(|window| window == [0x98, 0x03, 0x81, 0x80, 0x00])
    );
    let after = decode_table_model(&candidate, options(&candidate)).unwrap();
    assert_eq!(after.style_identifier(), 129);
    assert_eq!(after.style_preset_identifier(), Some(17));

    let inverse_plan =
        prepare_table_model_style_rewrite(&candidate, 129, 0, options(&candidate)).unwrap();
    let inverse = inverse_plan
        .execute(inverse_plan.execution_requirements().exact_limits())
        .unwrap()
        .0;
    assert_eq!(inverse, source);
}

#[test]
fn model_style_rewrite_execution_rejects_each_limit_minus_one() {
    let source = model(7, true);
    let prepared = prepare_table_model_style_rewrite(&source, 7, 129, options(&source)).unwrap();
    let requirements = prepared.execution_requirements();

    let mut limits = requirements.exact_limits();
    limits.max_input_bytes = requirements.input_bytes() - 1;
    assert!(matches!(
        prepared.execute(limits).unwrap_err().resource_limit(),
        Some(DecodeLimit::InputBytes { .. })
    ));

    let mut limits = requirements.exact_limits();
    limits.max_output_bytes = requirements.output_bytes() - 1;
    assert!(matches!(
        prepared.execute(limits).unwrap_err().resource_limit(),
        Some(DecodeLimit::OutputBytes { .. })
    ));

    let mut limits = requirements.exact_limits();
    limits.max_fields = requirements.fields() - 1;
    assert!(matches!(
        prepared.execute(limits).unwrap_err().resource_limit(),
        Some(DecodeLimit::Fields { .. })
    ));

    let mut limits = requirements.exact_limits();
    limits.max_work_bytes = requirements.work_bytes() - 1;
    assert!(matches!(
        prepared.execute(limits).unwrap_err().resource_limit(),
        Some(DecodeLimit::WorkBytes { .. })
    ));

    let mut limits = requirements.exact_limits();
    limits.max_depth = requirements.max_depth() - 1;
    assert!(matches!(
        prepared.execute(limits).unwrap_err().resource_limit(),
        Some(DecodeLimit::Nesting { .. })
    ));

    let mut limits = requirements.exact_limits();
    limits.max_allocations = requirements.allocations() - 1;
    assert!(matches!(
        prepared.execute(limits).unwrap_err().resource_limit(),
        Some(DecodeLimit::Allocations { .. })
    ));

    let mut limits = requirements.exact_limits();
    limits.max_retained_bytes = requirements.retained_bytes() - 1;
    assert!(matches!(
        prepared.execute(limits).unwrap_err().resource_limit(),
        Some(DecodeLimit::RetainedBytes { .. })
    ));

    let mut limits = requirements.exact_limits();
    limits.max_scratch_bytes = requirements.scratch_bytes() - 1;
    assert!(matches!(
        prepared.execute(limits).unwrap_err().resource_limit(),
        Some(DecodeLimit::ScratchBytes { .. })
    ));
}

#[test]
fn model_style_edge_rewrite_preserves_unknown_bytes_and_reports_exact_limits() {
    let source = model(7, true);
    let (snapshot, _) = decode_table_model_with_report(&source, options(&source)).unwrap();
    assert_eq!(snapshot.style_identifier(), 7);
    let prepared = prepare_table_model_style_rewrite(&source, 7, 129, options(&source)).unwrap();
    let requirements = prepared.execution_requirements();
    let (candidate, report) = prepared.execute(requirements.exact_limits()).unwrap();
    assert_eq!(report.output_bytes(), candidate.len());
    assert_eq!(report.fields(), requirements.fields());
    assert_eq!(report.work_bytes(), requirements.work_bytes());
    assert_eq!(report.retained_bytes(), requirements.retained_bytes());
    assert_eq!(report.scratch_bytes(), requirements.scratch_bytes());
    assert!(
        candidate
            .windows(5)
            .any(|window| window == [0x98, 0x03, 0x81, 0x80, 0x00])
    );
    assert_eq!(
        decode_table_model(&candidate, options(&candidate))
            .unwrap()
            .style_identifier(),
        129
    );
    assert!(
        prepare_table_model_style_rewrite(
            &source,
            7,
            129,
            options(&source).with_max_output_bytes(candidate.len() - 1)
        )
        .is_err()
    );
    let prepared = prepare_table_model_style_rewrite(&source, 7, 129, options(&source)).unwrap();
    let requirements = prepared.execution_requirements();
    let mut low_allocations = requirements.exact_limits();
    low_allocations.max_allocations = requirements.allocations().saturating_sub(1);
    let error = prepared.execute(low_allocations).unwrap_err();
    assert!(matches!(
        error.resource_limit(),
        Some(DecodeLimit::Allocations { .. })
    ));
}

#[test]
fn style_projection_inheritance_and_cycle_are_bounded() {
    let base_payload = style(
        None,
        AppearanceOverrides {
            body_horizontal: Some(false),
            ..Default::default()
        },
    );
    let child_payload = style(
        Some(9),
        AppearanceOverrides {
            row_banding: Some(true),
            ..Default::default()
        },
    );
    let base = decode_table_style(&base_payload, options(&base_payload)).unwrap();
    let child = decode_table_style(&child_payload, options(&child_payload)).unwrap();
    let nodes = [TableStyleNode::new(9, base), TableStyleNode::new(10, child)];
    let effective = resolve_table_style_appearance(&nodes, 10, options(&base_payload)).unwrap();
    assert!(effective.row_banding);
    assert!(!effective.body_horizontal);
    let cycle_payload = style(
        Some(10),
        AppearanceOverrides {
            row_banding: Some(true),
            ..Default::default()
        },
    );
    let cycle_style = decode_table_style(&cycle_payload, options(&cycle_payload)).unwrap();
    let cycle = [TableStyleNode::new(10, cycle_style)];
    assert!(resolve_table_style_appearance(&cycle, 10, options(&cycle_payload)).is_err());

    let duplicate_nodes = [
        TableStyleNode::new(10, child),
        TableStyleNode::new(10, base),
    ];
    assert!(resolve_table_style_appearance(&duplicate_nodes, 10, options(&base_payload)).is_err());
}

#[test]
fn canonical_variation_uses_strict_presence_and_limits() {
    let payload = canonical_table_style_variation(
        TableStyleVariationWrite {
            parent_identifier: 7,
            stylesheet_identifier: 8,
            overrides: AppearanceOverrides {
                row_banding: Some(true),
                row_sizing: Some(true),
                body_horizontal: Some(true),
                body_vertical: Some(false),
                header_columns_horizontal: Some(true),
                header_rows_vertical: Some(false),
                footer_rows_vertical: Some(true),
            },
        },
        DecodeOptions::for_source(&[])
            .with_max_output_bytes(1024)
            .with_max_fields(64)
            .with_max_work_bytes(4096)
            .with_max_allocations(16),
    )
    .unwrap();
    assert!(!payload.bytes().is_empty());
    let decoded = decode_table_style_with_report(
        payload.bytes(),
        DecodeOptions::for_source(payload.bytes())
            .with_max_output_bytes(1024)
            .with_max_fields(64)
            .with_max_work_bytes(4096),
    )
    .unwrap();
    assert_eq!(payload.report().output_bytes(), decoded.1.input_bytes());
    assert_eq!(payload.report().fields(), decoded.1.fields());
    assert_eq!(payload.report().work_bytes(), decoded.1.work_bytes());
    assert_eq!(payload.report().max_depth(), decoded.1.max_depth());
    assert_eq!(decoded.0.parent_identifier(), Some(7));
    assert!(
        canonical_table_style_variation(
            TableStyleVariationWrite {
                parent_identifier: 7,
                stylesheet_identifier: 8,
                overrides: AppearanceOverrides::default()
            },
            DecodeOptions::for_source(&[]).with_max_output_bytes(1)
        )
        .is_err()
    );
    assert!(matches!(
        canonical_table_style_variation(
            TableStyleVariationWrite {
                parent_identifier: 7,
                stylesheet_identifier: 8,
                overrides: AppearanceOverrides {
                    row_banding: Some(true),
                    row_sizing: Some(true),
                    body_horizontal: Some(true),
                    body_vertical: Some(false),
                    header_columns_horizontal: Some(true),
                    header_rows_vertical: Some(false),
                    footer_rows_vertical: Some(true),
                },
            },
            DecodeOptions::for_source(&[])
                .with_max_output_bytes(1024)
                .with_max_fields(64)
                .with_max_work_bytes(4096)
                .with_max_allocations(15),
        )
        .unwrap_err()
        .resource_limit(),
        Some(DecodeLimit::Allocations { .. })
    ));
}

#[test]
fn canonical_variation_readback_rejects_each_limit_minus_one() {
    let write = TableStyleVariationWrite {
        parent_identifier: 7,
        stylesheet_identifier: 8,
        overrides: AppearanceOverrides {
            row_banding: Some(true),
            row_sizing: Some(true),
            body_horizontal: Some(false),
            body_vertical: Some(true),
            header_columns_horizontal: Some(false),
            header_rows_vertical: Some(true),
            footer_rows_vertical: Some(false),
        },
    };
    let base_options = DecodeOptions::for_source(&[])
        .with_max_output_bytes(4096)
        .with_max_fields(128)
        .with_max_work_bytes(16_384)
        .with_recursion_limit(16)
        .with_max_allocations(32);
    let payload = canonical_table_style_variation(write, base_options).unwrap();
    let report = payload.report();
    assert!(report.output_bytes() > 0);
    assert!(report.fields() > 0);
    assert!(report.work_bytes() > 0);
    assert!(report.max_depth() > 0);
    assert!(report.allocations() > 0);
    assert_eq!(report.retained_bytes(), report.output_bytes());
    assert_eq!(report.scratch_bytes(), report.output_bytes());

    let decoded = decode_table_style_with_report(payload.bytes(), options(payload.bytes()))
        .unwrap()
        .0;
    assert_eq!(decoded.parent_identifier(), Some(write.parent_identifier));
    assert_eq!(
        decoded.stylesheet_identifier(),
        Some(write.stylesheet_identifier)
    );
    assert_eq!(decoded.overrides(), write.overrides);

    let exact_options = DecodeOptions::for_source(&[])
        .with_max_output_bytes(report.output_bytes())
        .with_max_fields(report.fields())
        .with_max_work_bytes(report.work_bytes())
        .with_recursion_limit(report.max_depth())
        .with_max_allocations(report.allocations())
        .with_max_retained_bytes(report.retained_bytes())
        .with_max_scratch_bytes(report.scratch_bytes());
    assert!(canonical_table_style_variation(write, exact_options).is_ok());

    let mut limited = base_options;
    limited.max_output_bytes = report.output_bytes() - 1;
    assert!(matches!(
        canonical_table_style_variation(write, limited)
            .unwrap_err()
            .resource_limit(),
        Some(DecodeLimit::OutputBytes { .. })
    ));

    let mut limited = base_options;
    limited.max_fields = report.fields() - 1;
    assert!(matches!(
        canonical_table_style_variation(write, limited)
            .unwrap_err()
            .resource_limit(),
        Some(DecodeLimit::Fields { .. })
    ));

    let mut limited = base_options;
    limited.max_work_bytes = report.work_bytes() - 1;
    assert!(matches!(
        canonical_table_style_variation(write, limited)
            .unwrap_err()
            .resource_limit(),
        Some(DecodeLimit::WorkBytes { .. })
    ));

    let mut limited = base_options;
    limited.recursion_limit = report.max_depth() - 1;
    assert!(matches!(
        canonical_table_style_variation(write, limited)
            .unwrap_err()
            .resource_limit(),
        Some(DecodeLimit::Nesting { .. })
    ));

    let mut limited = base_options;
    limited.max_allocations = report.allocations() - 1;
    assert!(matches!(
        canonical_table_style_variation(write, limited)
            .unwrap_err()
            .resource_limit(),
        Some(DecodeLimit::Allocations { .. })
    ));

    let mut limited = base_options;
    limited.max_retained_bytes = report.retained_bytes() - 1;
    assert!(matches!(
        canonical_table_style_variation(write, limited)
            .unwrap_err()
            .resource_limit(),
        Some(DecodeLimit::RetainedBytes { .. })
    ));

    let mut limited = base_options;
    limited.max_scratch_bytes = report.scratch_bytes() - 1;
    assert!(matches!(
        canonical_table_style_variation(write, limited)
            .unwrap_err()
            .resource_limit(),
        Some(DecodeLimit::ScratchBytes { .. })
    ));
}

#[test]
fn stylesheet_append_preserves_source_and_checks_duplicate_style() {
    let source = vec![0x98, 0x03, 0x81, 0x80, 0x00];
    let append = StylesheetStyleAppend {
        style_identifier: 7,
        parent_identifier: None,
    };
    let (candidate, report) = append_stylesheet_style(
        &source,
        append,
        DecodeOptions::for_source(&source).with_max_output_bytes(1024),
    )
    .unwrap();
    assert!(candidate.starts_with(&source));
    assert_eq!(report.output_bytes(), candidate.len());
    assert_eq!(
        decode_stylesheet(&candidate, DecodeOptions::for_source(&candidate))
            .unwrap()
            .style_count(),
        1
    );
    assert!(
        append_stylesheet_style(
            &candidate,
            append,
            DecodeOptions::for_source(&candidate).with_max_output_bytes(1024)
        )
        .is_err()
    );
}

#[test]
fn stylesheet_append_execution_rejects_each_limit_minus_one_and_dependencies() {
    let source = length_field(SHEET_STYLES_FIELD, &reference_payload(7));
    let append = StylesheetStyleAppend {
        style_identifier: 9,
        parent_identifier: None,
    };
    let prepared = prepare_stylesheet_append(&source, append, options(&source)).unwrap();
    let requirements = prepared.execution_requirements();
    let (candidate, _) = prepared.execute(requirements.exact_limits()).unwrap();
    assert_eq!(candidate.len(), requirements.retained_bytes());
    assert_eq!(
        decode_stylesheet(&candidate, options(&candidate))
            .unwrap()
            .style_count(),
        2
    );
    assert_eq!(
        source,
        length_field(SHEET_STYLES_FIELD, &reference_payload(7))
    );

    let mut limits = requirements.exact_limits();
    limits.max_input_bytes = requirements.input_bytes() - 1;
    assert!(matches!(
        prepared.execute(limits).unwrap_err().resource_limit(),
        Some(DecodeLimit::InputBytes { .. })
    ));

    let mut limits = requirements.exact_limits();
    limits.max_output_bytes = requirements.output_bytes() - 1;
    assert!(matches!(
        prepared.execute(limits).unwrap_err().resource_limit(),
        Some(DecodeLimit::OutputBytes { .. })
    ));

    let mut limits = requirements.exact_limits();
    limits.max_fields = requirements.fields() - 1;
    assert!(matches!(
        prepared.execute(limits).unwrap_err().resource_limit(),
        Some(DecodeLimit::Fields { .. })
    ));

    let mut limits = requirements.exact_limits();
    limits.max_work_bytes = requirements.work_bytes() - 1;
    assert!(matches!(
        prepared.execute(limits).unwrap_err().resource_limit(),
        Some(DecodeLimit::WorkBytes { .. })
    ));

    let mut limits = requirements.exact_limits();
    limits.max_depth = requirements.max_depth() - 1;
    assert!(matches!(
        prepared.execute(limits).unwrap_err().resource_limit(),
        Some(DecodeLimit::Nesting { .. })
    ));

    let mut limits = requirements.exact_limits();
    limits.max_allocations = requirements.allocations() - 1;
    assert!(matches!(
        prepared.execute(limits).unwrap_err().resource_limit(),
        Some(DecodeLimit::Allocations { .. })
    ));

    let mut limits = requirements.exact_limits();
    limits.max_retained_bytes = requirements.retained_bytes() - 1;
    assert!(matches!(
        prepared.execute(limits).unwrap_err().resource_limit(),
        Some(DecodeLimit::RetainedBytes { .. })
    ));

    let mut limits = requirements.exact_limits();
    limits.max_scratch_bytes = requirements.scratch_bytes() - 1;
    assert!(matches!(
        prepared.execute(limits).unwrap_err().resource_limit(),
        Some(DecodeLimit::ScratchBytes { .. })
    ));

    assert!(
        prepare_stylesheet_append(
            &source,
            StylesheetStyleAppend {
                style_identifier: 7,
                parent_identifier: None,
            },
            options(&source),
        )
        .unwrap_err()
        .is_invalid()
    );
    assert!(
        prepare_stylesheet_append(
            &source,
            StylesheetStyleAppend {
                style_identifier: 9,
                parent_identifier: Some(99),
            },
            options(&source),
        )
        .unwrap_err()
        .is_invalid()
    );

    let parent_plan = prepare_stylesheet_append(
        &source,
        StylesheetStyleAppend {
            style_identifier: 9,
            parent_identifier: Some(7),
        },
        options(&source)
            .with_max_output_bytes(1024)
            .with_max_work_bytes(4096),
    )
    .unwrap();
    let (parent_candidate, _) = parent_plan
        .execute(parent_plan.execution_requirements().exact_limits())
        .unwrap();
    assert_eq!(
        decode_stylesheet(&parent_candidate, options(&parent_candidate))
            .unwrap()
            .style_count(),
        2
    );
}

#[test]
fn malformed_known_scalars_and_unbalanced_groups_fail_closed() {
    let mut source = model(7, false);
    source.extend_from_slice(&[0x18, 0x02]);
    assert!(decode_table_model(&source, options(&source)).is_err());
    assert!(
        decode_table_model(
            &[0x9b, 0x03, 0x08, 0x00],
            options(&[0x9b, 0x03, 0x08, 0x00])
        )
        .is_err()
    );
}

#[test]
fn balanced_unknown_groups_before_and_after_known_edges_are_raw_preserved() {
    let mut source = unknown_group();
    source.extend_from_slice(&model(7, false));
    source.extend_from_slice(&unknown_group());
    let prepared = prepare_table_model_style_rewrite(
        &source,
        7,
        129,
        options(&source).with_max_work_bytes(4096),
    )
    .unwrap();
    let (candidate, report) = prepared
        .execute(prepared.execution_requirements().exact_limits())
        .unwrap();
    assert_eq!(report.output_bytes(), candidate.len());
    assert_eq!(candidate[..4], source[..4]);
    assert_eq!(
        &candidate[candidate.len() - 4..],
        &source[source.len() - 4..]
    );
    assert_eq!(
        decode_table_model(&candidate, options(&candidate))
            .unwrap()
            .style_identifier(),
        129
    );
}

#[test]
fn balanced_unknown_groups_do_not_swallow_style_or_registry_fields() {
    let mut style_source = unknown_group();
    style_source.extend_from_slice(&style(
        None,
        AppearanceOverrides {
            body_horizontal: Some(false),
            ..Default::default()
        },
    ));
    style_source.extend_from_slice(&unknown_group());
    let style_snapshot = decode_table_style(&style_source, options(&style_source)).unwrap();
    assert_eq!(style_snapshot.raw(), style_source.as_slice());
    assert_eq!(style_snapshot.overrides().body_horizontal, Some(false));

    let stylesheet_unknown_group = || vec![0x33, 0x08, 0x00, 0x34];
    let mut stylesheet_source = stylesheet_unknown_group();
    stylesheet_source.extend_from_slice(&length_field(SHEET_STYLES_FIELD, &reference_payload(7)));
    stylesheet_source.extend_from_slice(&stylesheet_unknown_group());
    let append = StylesheetStyleAppend {
        style_identifier: 9,
        parent_identifier: None,
    };
    let prepared = prepare_stylesheet_append(
        &stylesheet_source,
        append,
        options(&stylesheet_source)
            .with_max_output_bytes(1024)
            .with_max_work_bytes(4096),
    )
    .unwrap();
    let (candidate, _) = prepared
        .execute(prepared.execution_requirements().exact_limits())
        .unwrap();
    assert_eq!(
        &candidate[..stylesheet_unknown_group().len()],
        stylesheet_unknown_group().as_slice()
    );
    assert_eq!(
        decode_stylesheet(&candidate, options(&candidate))
            .unwrap()
            .style_count(),
        2
    );
}

#[test]
fn balanced_group_depth_is_a_typed_nesting_limit() {
    let mut source = Vec::new();
    source.extend(std::iter::repeat_n(0x13, 6));
    source.extend_from_slice(&[0x08, 0x00]);
    source.extend(std::iter::repeat_n(0x14, 6));
    source.extend_from_slice(&model(7, false));
    let error = decode_table_model(&source, options(&source).with_recursion_limit(3)).unwrap_err();
    assert!(matches!(
        error.resource_limit(),
        Some(DecodeLimit::Nesting { .. })
    ));
}

#[test]
fn reference_known_fields_are_unique_local_and_canonical() {
    let mut duplicate_type = reference_payload(7);
    duplicate_type.extend_from_slice(&varint_field(2, 0));
    duplicate_type.extend_from_slice(&varint_field(2, 0));
    let source = length_field(MODEL_STYLE_FIELD, &duplicate_type);
    assert!(decode_table_model(&source, options(&source)).is_err());

    let mut external = reference_payload(7);
    external.extend_from_slice(&bool_field(3, true));
    let source = length_field(MODEL_STYLE_FIELD, &external);
    assert!(decode_table_model(&source, options(&source)).is_err());

    let mut unsupported = reference_payload(7);
    unsupported.extend_from_slice(&varint_field(2, 1));
    let source = length_field(MODEL_STYLE_FIELD, &unsupported);
    assert!(decode_table_model(&source, options(&source)).is_err());
}

#[test]
fn stylesheet_registry_edges_are_global_and_parent_append_is_in_place() {
    let mut source = length_field(SHEET_STYLES_FIELD, &reference_payload(7));
    source.extend_from_slice(&length_field(SHEET_STYLES_FIELD, &reference_payload(9)));
    source.extend_from_slice(&length_field(SHEET_CHILDREN_FIELD, &children_entry(7, 9)));
    let append = StylesheetStyleAppend {
        style_identifier: 11,
        parent_identifier: Some(7),
    };
    let append_options = options(&source)
        .with_max_work_bytes(4096)
        .with_max_styles(3);
    let prepared = prepare_stylesheet_append(&source, append, append_options).unwrap();
    let requirements = prepared.execution_requirements();
    let (candidate, report) = prepared.execute(requirements.exact_limits()).unwrap();
    assert_eq!(report.output_bytes(), candidate.len());
    assert_eq!(report.fields(), requirements.fields());
    assert_eq!(report.work_bytes(), requirements.work_bytes());
    assert_eq!(report.allocations(), requirements.allocations());
    let scan = scan_stylesheet(&candidate, 256, 4096, 16, 3, None)
        .unwrap()
        .0;
    assert_eq!(scan.style_count, 3);
    assert_eq!(scan.child_entry_parent_len, 1);
    assert_eq!(scan.child_edges_len, 2);
    assert!(append_stylesheet_style(&source, append, append_options.with_max_styles(2),).is_err());
    let prepared = prepare_stylesheet_append(&source, append, append_options).unwrap();
    let requirements = prepared.execution_requirements();
    let mut low_allocations = requirements.exact_limits();
    low_allocations.max_allocations = requirements.allocations().saturating_sub(1);
    let error = prepared.execute(low_allocations).unwrap_err();
    assert!(matches!(
        error.resource_limit(),
        Some(DecodeLimit::Allocations { .. })
    ));

    let mut bad_identified = length_field(SHEET_STYLES_FIELD, &reference_payload(7));
    bad_identified.extend_from_slice(&length_field(
        SHEET_IDENTIFIED_STYLES_FIELD,
        &identified(b"main", 8),
    ));
    assert!(decode_stylesheet(&bad_identified, options(&bad_identified)).is_err());

    let mut bad_child = length_field(SHEET_STYLES_FIELD, &reference_payload(7));
    bad_child.extend_from_slice(&length_field(SHEET_CHILDREN_FIELD, &children_entry(7, 8)));
    assert!(decode_stylesheet(&bad_child, options(&bad_child)).is_err());

    let mut versioned_payload = length_field(VERSIONED_STYLES_FIELD, &reference_payload(17));
    versioned_payload.extend_from_slice(&length_field(
        VERSIONED_IDENTIFIED_STYLES_FIELD,
        &identified(b"historical", 17),
    ));
    let mut versioned = length_field(SHEET_STYLES_FIELD, &reference_payload(7));
    versioned.extend_from_slice(&length_field(7, &versioned_payload));
    let prepared = prepare_stylesheet_append(
        &versioned,
        append,
        options(&versioned)
            .with_max_output_bytes(1024)
            .with_max_work_bytes(8192),
    )
    .unwrap();
    let (versioned_candidate, _) = prepared
        .execute(prepared.execution_requirements().exact_limits())
        .unwrap();
    assert!(
        versioned_candidate
            .windows(versioned_payload.len())
            .any(|window| window == versioned_payload.as_slice())
    );

    let reserved_append = StylesheetStyleAppend {
        style_identifier: 17,
        parent_identifier: Some(7),
    };
    assert!(
        prepare_stylesheet_append(
            &versioned,
            reserved_append,
            options(&versioned)
                .with_max_output_bytes(1024)
                .with_max_work_bytes(8192),
        )
        .is_err()
    );

    let mut duplicate_version = versioned.clone();
    duplicate_version.extend_from_slice(&length_field(7, &versioned_payload));
    assert!(decode_stylesheet(&duplicate_version, options(&duplicate_version)).is_err());
}

#[test]
fn legacy_and_modern_header_overrides_must_agree() {
    let mut super_payload = length_field(STYLE_STYLESHEET_FIELD, &reference_payload(8));
    super_payload.extend_from_slice(&bool_field(STYLE_VARIATION_FIELD, true));
    let mut properties = bool_field(PROPERTIES_LEGACY_HEADER_COLUMN_FIELD, true);
    properties.extend_from_slice(&bool_field(PROPERTIES_HEADER_COLUMN_FIELD, true));
    let mut source = length_field(STYLE_SUPER_FIELD, &super_payload);
    source.extend_from_slice(&length_field(STYLE_PROPERTIES_FIELD, &properties));
    let snapshot = decode_table_style(&source, options(&source)).unwrap();
    assert_eq!(snapshot.overrides().header_columns_horizontal, Some(true));

    properties = bool_field(PROPERTIES_LEGACY_HEADER_COLUMN_FIELD, false);
    properties.extend_from_slice(&bool_field(PROPERTIES_HEADER_COLUMN_FIELD, true));
    let mut conflicting = length_field(STYLE_SUPER_FIELD, &super_payload);
    conflicting.extend_from_slice(&length_field(STYLE_PROPERTIES_FIELD, &properties));
    assert!(decode_table_style(&conflicting, options(&conflicting)).is_err());

    let mut duplicate_variation_super = length_field(STYLE_STYLESHEET_FIELD, &reference_payload(8));
    duplicate_variation_super.extend_from_slice(&bool_field(STYLE_VARIATION_FIELD, false));
    duplicate_variation_super.extend_from_slice(&bool_field(STYLE_VARIATION_FIELD, false));
    let duplicate_variation = length_field(STYLE_SUPER_FIELD, &duplicate_variation_super);
    assert!(decode_table_style(&duplicate_variation, options(&duplicate_variation)).is_err());

    let mut duplicate_count = length_field(STYLE_SUPER_FIELD, &super_payload);
    duplicate_count.extend_from_slice(&varint_field(STYLE_OVERRIDE_COUNT_FIELD, 7));
    duplicate_count.extend_from_slice(&varint_field(STYLE_OVERRIDE_COUNT_FIELD, 7));
    assert!(decode_table_style(&duplicate_count, options(&duplicate_count)).is_err());
}
