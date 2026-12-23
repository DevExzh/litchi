use super::{
    CHART_DRAWABLE_SUPER_FIELD, ChartCaptionSnapshot, ChartCaptionWrite, DRAWABLE_CAPTION_FIELD,
    DecodeOptions, WireResourceLimit, decode_chart_caption, decode_chart_caption_identifier,
    output_allocations, reserve_output, reset_output_allocations,
    rewrite_chart_caption_with_report,
};

fn options(source: &[u8]) -> DecodeOptions {
    DecodeOptions::new(
        source.len().max(1),
        source.len().saturating_mul(4).max(1),
        source.len().saturating_mul(8).max(1),
        8,
    )
}

fn chart_with_caption(identifier: u64) -> Vec<u8> {
    let reference = [vec![0x08], varint(identifier)].concat();
    chart_with_reference(&reference)
}

fn chart_with_reference(reference: &[u8]) -> Vec<u8> {
    let drawable = [
        vec![0x5a],
        varint(reference.len() as u64),
        reference.to_vec(),
    ]
    .concat();
    [vec![0x0a], varint(drawable.len() as u64), drawable].concat()
}

fn aggregate_rewrite_work(source: &[u8], write: ChartCaptionWrite) -> (usize, usize) {
    let options = DecodeOptions::new(source.len(), usize::MAX, usize::MAX, 8)
        .with_max_output_bytes(source.len() + 32);
    let (_, report) =
        rewrite_chart_caption_with_report(source, write, options).expect("permissive rewrite");
    (report.output_bytes(), report.work_bytes())
}

fn varint(mut value: u64) -> Vec<u8> {
    let mut output = Vec::new();
    loop {
        let mut byte = (value & 0x7f) as u8;
        value >>= 7;
        if value != 0 {
            byte |= 0x80;
        }
        output.push(byte);
        if value == 0 {
            return output;
        }
    }
}

fn field_varint(number: u32, value: u64) -> Vec<u8> {
    [varint(u64::from(number) << 3), varint(value)].concat()
}

fn field_varint_raw(number: u32, value: &[u8]) -> Vec<u8> {
    [varint(u64::from(number) << 3), value.to_vec()].concat()
}

fn field_bytes(number: u32, value: &[u8]) -> Vec<u8> {
    [
        varint((u64::from(number) << 3) | 2),
        varint(value.len() as u64),
        value.to_vec(),
    ]
    .concat()
}

#[test]
fn selected_caption_edge_matches_borrowed_projection() {
    let source = chart_with_caption(42);
    let snapshot = decode_chart_caption(&source, options(&source)).expect("caption");
    assert!(snapshot.has_drawable());
    assert_eq!(snapshot.caption_identifier(), Some(42));
    assert_eq!(
        decode_chart_caption_identifier(&source, options(&source)),
        Ok(Some(42))
    );
}

#[test]
fn absent_super_and_caption_edges_remain_absent() {
    let source = Vec::new();
    let snapshot = decode_chart_caption(&source, options(&source)).expect("absence");
    assert_eq!(snapshot, ChartCaptionSnapshot { drawable: None });
    assert_eq!(snapshot.caption_identifier(), None);
    let drawable_without_caption = vec![0x0a, 0x00];
    let snapshot = decode_chart_caption(
        &drawable_without_caption,
        options(&drawable_without_caption),
    )
    .expect("empty drawable");
    assert!(snapshot.has_drawable());
    assert_eq!(
        decode_chart_caption_identifier(
            &drawable_without_caption,
            options(&drawable_without_caption)
        ),
        Ok(None)
    );
}

#[test]
fn unknown_chart_extension_and_drawable_fields_are_not_materialized() {
    let mut source = chart_with_caption(42);
    source.extend([0x82, 0x01, 0x01, 0xff]); // unknown chart extension field 16
    let before = source.clone();
    assert_eq!(
        decode_chart_caption_identifier(&source, options(&source)).expect("unknowns"),
        Some(42)
    );
    assert_eq!(source, before);
}

#[test]
fn unknown_overlong_scalar_values_are_accepted_and_retained_byte_for_byte() {
    // Field 16's key is canonical; its value 1 is deliberately encoded
    // with one redundant continuation byte. Unknown scalar values are
    // source-authoritative, while selected known values remain strict.
    let unknown = field_varint_raw(16, &[0x81, 0x00]);
    let mut source = chart_with_caption(7);
    source.extend_from_slice(&unknown);
    let rewrite_options =
        DecodeOptions::new(source.len(), source.len().saturating_mul(4), usize::MAX, 8)
            .with_max_output_bytes(source.len() + 32);
    assert_eq!(
        decode_chart_caption_identifier(&source, options(&source)),
        Ok(Some(7))
    );
    let (rewritten, _) =
        rewrite_chart_caption_with_report(&source, ChartCaptionWrite::new(300), rewrite_options)
            .expect("unknown scalar value remains source-authoritative");
    assert!(
        rewritten
            .windows(unknown.len())
            .any(|window| window == unknown)
    );
    assert_eq!(
        decode_chart_caption_identifier(&rewritten, options(&rewritten)),
        Ok(Some(300))
    );
}

#[test]
fn selected_known_scalar_values_remain_strict() {
    let source = chart_with_reference(&[0x08, 0x81, 0x00]);
    let error = decode_chart_caption(&source, options(&source))
        .expect_err("selected identifier overlong value");
    assert_eq!(error.noncanonical_reason(), Some("protobuf varint value"));
}

#[test]
fn unknown_group_depth_is_reported_and_exactly_bounded() {
    let unknown_group = [0x9b, 0x03, 0x08, 0x01, 0x9c, 0x03];
    let reference = [unknown_group.to_vec(), field_varint(1, 7)].concat();
    let source = chart_with_reference(&reference);
    let (_, report) = super::decode_chart_caption_with_report(
        &source,
        DecodeOptions::new(source.len(), usize::MAX, usize::MAX, 4),
    )
    .expect("group at the exact nesting boundary");
    assert_eq!(report.max_depth(), 4);

    let exact = DecodeOptions::new(source.len(), report.fields(), report.work_bytes(), 4);
    let (_, replay) =
        super::decode_chart_caption_with_report(&source, exact).expect("exact group report replay");
    assert_eq!(replay.fields(), report.fields());
    assert_eq!(replay.work_bytes(), report.work_bytes());
    assert_eq!(replay.max_depth(), report.max_depth());

    let below = DecodeOptions::new(source.len(), report.fields(), report.work_bytes(), 3);
    let error = super::decode_chart_caption_with_report(&source, below)
        .expect_err("one level below group boundary");
    assert_eq!(
        error.wire_resource_limit(),
        Some(WireResourceLimit::Nesting {
            observed: 4,
            maximum: 3,
        })
    );
}

#[test]
fn malformed_selected_envelopes_are_rejected() {
    let malformed = [
        vec![0x0a, 0x01, 0x5a],             // truncated drawable caption
        vec![0x0a, 0x02, 0x5a, 0x00],       // missing required identifier
        vec![0x0a, 0x03, 0x5a, 0x02, 0x08], // truncated reference
        vec![0x0a, 0x05, 0x5a, 0x03, 0x08, 0x01, 0x08, 0x02], // duplicate id
        vec![0x0a, 0x02, 0x58, 0x01],       // wrong wire for caption
        vec![0x0a, 0x00, 0x0a, 0x00],       // duplicate super
    ];
    for source in malformed {
        assert!(
            decode_chart_caption(&source, options(&source)).is_err(),
            "{source:?}"
        );
    }
}

#[test]
fn canonicality_and_limits_fail_before_projection() {
    let source = chart_with_caption(42);
    assert_eq!(
        decode_chart_caption(
            &source,
            DecodeOptions::new(source.len() - 1, 32, source.len() * 8, 8),
        )
        .expect_err("byte cap")
        .wire_resource_limit(),
        Some(WireResourceLimit::Bytes {
            observed: source.len(),
            maximum: source.len() - 1,
        })
    );
    assert_eq!(
        decode_chart_caption(
            &source,
            DecodeOptions::new(source.len(), 2, source.len() * 8, 8),
        )
        .expect_err("field cap")
        .field_limit_values(),
        Some((3, 2))
    );
    let work = source.len() * 2 + 1;
    assert_eq!(
        decode_chart_caption(&source, DecodeOptions::new(source.len(), 32, work, 8),)
            .expect_err("work cap")
            .work_limit_values(),
        Some((20, work))
    );
    let noncanonical = vec![0x0a, 0x80, 0x00];
    assert_eq!(
        decode_chart_caption(&noncanonical, options(&noncanonical))
            .expect_err("noncanonical length")
            .noncanonical_reason(),
        Some("length-delimited size")
    );
    assert_eq!(
        decode_chart_caption(
            &source,
            DecodeOptions::new(source.len(), 32, source.len() * 8, 0),
        )
        .expect_err("nesting cap")
        .wire_resource_limit(),
        Some(WireResourceLimit::Nesting {
            observed: 0,
            maximum: 64,
        })
    );
}

#[test]
fn source_bytes_are_immutable_on_success_and_refusal() {
    let source = chart_with_caption(7);
    let before = source.clone();
    let _ = decode_chart_caption(&source, options(&source));
    assert_eq!(source, before);
    let error = decode_chart_caption(
        &source,
        DecodeOptions::new(source.len() - 1, 32, source.len() * 8, 8),
    )
    .expect_err("refusal");
    assert!(error.wire_resource_limit().is_some());
    assert_eq!(source, before);
}

#[test]
fn rewrite_changes_only_identifier_and_preserves_unknown_spans() {
    let reference = [
        field_varint(99, 1),
        field_varint(1, 7),
        field_varint(2, 1),
        field_varint(1000, 42),
    ]
    .concat();
    let drawable = [
        field_varint(2, 9),
        field_bytes(DRAWABLE_CAPTION_FIELD, &reference),
        field_varint(13, 1),
    ]
    .concat();
    let source = [
        field_varint(16, 3),
        field_bytes(CHART_DRAWABLE_SUPER_FIELD, &drawable),
        field_varint(17, 4),
    ]
    .concat();
    // Rewrites charge source validation, sizing, emission, and candidate
    // readback through one aggregate budget. The decode helper's
    // source-relative work profile is intentionally per-pass and is too
    // small for this nested rewrite; the exact inclusive aggregate
    // boundary is covered below.
    let rewrite_options = DecodeOptions::new(
        source.len(),
        source.len().saturating_mul(4).max(1),
        usize::MAX,
        8,
    )
    .with_max_output_bytes(source.len() + 32);
    let (rewritten, report) =
        rewrite_chart_caption_with_report(&source, ChartCaptionWrite::new(300), rewrite_options)
            .expect("rewrite");
    assert!(report.changed());
    assert_eq!(
        decode_chart_caption_identifier(&rewritten, options(&rewritten)),
        Ok(Some(300))
    );
    assert!(
        rewritten
            .windows(field_varint(99, 1).len())
            .any(|window| { window == field_varint(99, 1).as_slice() })
    );
    assert!(
        rewritten
            .windows(field_varint(1000, 42).len())
            .any(|window| { window == field_varint(1000, 42).as_slice() })
    );
    assert!(
        rewritten
            .windows(field_varint(16, 3).len())
            .any(|window| { window == field_varint(16, 3).as_slice() })
    );
    assert!(
        rewritten
            .windows(field_varint(17, 4).len())
            .any(|window| { window == field_varint(17, 4).as_slice() })
    );
    assert_ne!(rewritten, source);
    assert_eq!(
        decode_chart_caption_identifier(&source, options(&source)),
        Ok(Some(7))
    );
}

#[test]
fn selected_reference_known_optional_fields_are_strict_but_raw_preserved() {
    let unknown_group = [0x9b, 0x03, 0x08, 0x01, 0x9c, 0x03];
    let reference = [
        field_varint(2, u64::MAX),
        field_varint(1, 7),
        field_varint(3, 1),
        unknown_group.to_vec(),
    ]
    .concat();
    let source = chart_with_reference(&reference);
    let (rewritten, report) = rewrite_chart_caption_with_report(
        &source,
        ChartCaptionWrite::new(300),
        DecodeOptions::new(source.len(), source.len() * 4, usize::MAX, 8)
            .with_max_output_bytes(source.len() + 32),
    )
    .expect("canonical optional reference fields");
    assert_eq!(
        decode_chart_caption_identifier(&source, options(&source)),
        Ok(Some(7))
    );
    assert_eq!(
        decode_chart_caption_identifier(&rewritten, options(&rewritten)),
        Ok(Some(300))
    );
    let canonical_type = field_varint(2, u64::MAX);
    assert!(
        rewritten
            .windows(canonical_type.len())
            .any(|window| window == canonical_type.as_slice())
    );
    assert!(
        rewritten
            .windows(unknown_group.len())
            .any(|window| { window == unknown_group })
    );
    assert_eq!(report.allocations(), 1);
    assert_eq!(report.retained_bytes(), rewritten.len());
    assert_eq!(report.scratch_bytes(), 0);
    assert!(report.fields() > 0);
    assert!(report.work_bytes() > 0);
}

#[test]
fn selected_reference_known_optional_fields_reject_wrong_wire_duplicate_and_noncanonical() {
    let malformed = [
        chart_with_reference(&[0x12, 0x01, 0x01, 0x08, 0x01]), // deprecated_type bytes
        chart_with_reference(&[0x18, 0x02, 0x08, 0x01]),       // bool value 2
        chart_with_reference(&[0x10, 0x01, 0x10, 0x01, 0x08, 0x01]), // duplicate type
        chart_with_reference(&[0x18, 0x01, 0x18, 0x01, 0x08, 0x01]), // duplicate bool
        chart_with_reference(&[0x10, 0x81, 0x00, 0x08, 0x01]), // overlong type value
        chart_with_reference(&[0x90, 0x00, 0x01, 0x08, 0x01]), // overlong type key
    ];
    for source in malformed {
        assert!(
            decode_chart_caption(&source, options(&source)).is_err(),
            "malformed selected reference accepted: {source:?}"
        );
    }
}

#[test]
fn rewrite_report_replays_exact_output_and_field_limits() {
    let source = chart_with_caption(7);
    let write = ChartCaptionWrite::new(300);
    let permissive = DecodeOptions::new(source.len(), usize::MAX, usize::MAX, 8)
        .with_max_output_bytes(source.len() + 32);
    let (expected, report) =
        rewrite_chart_caption_with_report(&source, write, permissive).expect("permissive rewrite");
    let exact = DecodeOptions::new(source.len(), report.fields(), report.work_bytes(), 8)
        .with_max_output_bytes(report.output_bytes());
    let (actual, replay) =
        rewrite_chart_caption_with_report(&source, write, exact).expect("exact report replay");
    assert_eq!(actual, expected);
    assert_eq!(replay.output_bytes(), report.output_bytes());
    assert_eq!(replay.fields(), report.fields());
    assert_eq!(replay.work_bytes(), report.work_bytes());
    let below_fields =
        DecodeOptions::new(source.len(), report.fields() - 1, report.work_bytes(), 8)
            .with_max_output_bytes(report.output_bytes());
    assert!(
        rewrite_chart_caption_with_report(&source, write, below_fields)
            .expect_err("field budget below exact report")
            .field_limit_values()
            .is_some()
    );
}

#[test]
fn rewrite_limit_failures_happen_before_output_allocation() {
    let source = chart_with_caption(7);
    let write = ChartCaptionWrite::new(300);
    let permissive = DecodeOptions::new(source.len(), usize::MAX, usize::MAX, 8)
        .with_max_output_bytes(source.len() + 32);
    let (expected, report) =
        rewrite_chart_caption_with_report(&source, write, permissive).expect("permissive rewrite");

    reset_output_allocations();
    let (actual, _) = rewrite_chart_caption_with_report(
        &source,
        write,
        DecodeOptions::new(source.len(), report.fields(), report.work_bytes(), 8)
            .with_max_output_bytes(report.output_bytes()),
    )
    .expect("exact limits");
    assert_eq!(actual, expected);
    assert_eq!(output_allocations(), 1);

    for (label, options) in [
        (
            "fields",
            DecodeOptions::new(source.len(), report.fields() - 1, report.work_bytes(), 8)
                .with_max_output_bytes(report.output_bytes()),
        ),
        (
            "work",
            DecodeOptions::new(source.len(), report.fields(), report.work_bytes() - 1, 8)
                .with_max_output_bytes(report.output_bytes()),
        ),
        (
            "output",
            DecodeOptions::new(source.len(), report.fields(), report.work_bytes(), 8)
                .with_max_output_bytes(report.output_bytes() - 1),
        ),
        (
            "depth",
            DecodeOptions::new(
                source.len(),
                report.fields(),
                report.work_bytes(),
                report.max_depth() - 1,
            )
            .with_max_output_bytes(report.output_bytes()),
        ),
    ] {
        reset_output_allocations();
        let error = rewrite_chart_caption_with_report(&source, write, options).expect_err(label);
        assert_eq!(output_allocations(), 0, "{label} allocated output: {error}");
    }
}

#[test]
fn matching_rewrite_is_an_exact_noop_after_strict_decode() {
    let source = chart_with_caption(7);
    let options = options(&source).with_max_output_bytes(source.len());
    let (rewritten, report) =
        rewrite_chart_caption_with_report(&source, ChartCaptionWrite::new(7), options)
            .expect("no-op");
    assert_eq!(rewritten, source);
    assert!(!report.changed());
}

#[test]
fn output_reservation_enforces_exact_capacity_or_typed_allocation_error() {
    match reserve_output(17) {
        Ok(output) => assert_eq!(output.capacity(), 17),
        Err(error) => assert_eq!(error.allocation_amount(), Some(17)),
    }
}

#[test]
fn rewrite_work_budget_is_aggregate_and_exactly_inclusive() {
    let source = chart_with_caption(7);
    let write = ChartCaptionWrite::new(300);
    let (output_bytes, exact_work) = aggregate_rewrite_work(&source, write);

    let exact_options = DecodeOptions::new(source.len(), usize::MAX, exact_work, 8)
        .with_max_output_bytes(output_bytes);
    reset_output_allocations();
    rewrite_chart_caption_with_report(&source, write, exact_options)
        .expect("the exact aggregate work ceiling is inclusive");
    assert_eq!(output_allocations(), 1);

    let below_options = DecodeOptions::new(source.len(), usize::MAX, exact_work - 1, 8)
        .with_max_output_bytes(output_bytes);
    reset_output_allocations();
    let error = rewrite_chart_caption_with_report(&source, write, below_options)
        .expect_err("one byte below aggregate work must fail");
    assert_eq!(output_allocations(), 0);
    assert_eq!(
        error.work_limit_values(),
        Some((exact_work, exact_work - 1))
    );
}
