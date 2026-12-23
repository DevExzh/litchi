use super::{
    Budget, CAPTION_INFO_KIND_FIELD, CaptionInfoWrite, DecodeOptions, decode_caption_info,
    decode_caption_info_with_budget, measure_caption_info, reserve_output,
    rewrite_caption_info_into, rewrite_caption_info_with_report, validate_decode_input,
};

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

fn field_bytes(number: u32, value: &[u8]) -> Vec<u8> {
    [
        varint((u64::from(number) << 3) | 2),
        varint(value.len() as u64),
        value.to_vec(),
    ]
    .concat()
}

fn reference(identifier: u64) -> Vec<u8> {
    [field_varint(1, identifier), field_varint(90, 7)].concat()
}

fn caption_info() -> Vec<u8> {
    caption_info_with_text_box(1)
}

fn caption_info_with_text_box(value: u64) -> Vec<u8> {
    let drawable = field_bytes(2, &reference(11));
    let shape = [field_bytes(1, &drawable), field_bytes(2, &reference(22))].concat();
    let shape_info = [
        field_bytes(1, &shape),
        field_bytes(2, &reference(33)),
        field_bytes(4, &reference(44)),
        field_varint(6, value),
    ]
    .concat();
    [
        field_bytes(1, &shape_info),
        field_bytes(2, &reference(55)),
        field_varint(CAPTION_INFO_KIND_FIELD, 1),
    ]
    .concat()
}

fn options(source: &[u8]) -> DecodeOptions {
    DecodeOptions::for_source(source)
}

fn aggregate_rewrite_work(source: &[u8], write: CaptionInfoWrite<'_>) -> (usize, usize) {
    let options = DecodeOptions::new(source.len(), usize::MAX, usize::MAX, 8)
        .with_max_output_bytes(source.len() * 8);
    let mut budget = Budget::new(options);
    decode_caption_info_with_budget(source, options, &mut budget).expect("source decode");
    let mut changed = 0;
    let output_bytes = measure_caption_info(source, options, write, &mut budget, &mut changed)
        .expect("rewrite measure");
    let mut output = reserve_output(output_bytes).expect("rewrite allocation");
    let mut written = 0;
    rewrite_caption_info_into(
        source,
        options,
        write,
        &mut budget,
        &mut output,
        &mut written,
    )
    .expect("rewrite pass");
    let readback_options = options
        .with_max_message_bytes(options.max_message_bytes.max(output.len()))
        .with_max_output_bytes(options.max_output_bytes.max(output.len()));
    validate_decode_input(&output, readback_options).expect("readback input");
    decode_caption_info_with_budget(&output, readback_options, &mut budget)
        .expect("rewrite readback");
    assert_eq!(written, changed);
    (output_bytes, budget.work_bytes)
}

#[test]
fn selected_caption_info_chain_matches_private_projection() {
    let source = caption_info();
    let snapshot = decode_caption_info(&source, options(&source)).expect("caption info");
    assert_eq!(snapshot.parent_identifier(), 11);
    assert_eq!(snapshot.deprecated_storage_identifier(), Some(33));
    assert_eq!(snapshot.owned_storage_identifier(), Some(44));
    assert_eq!(snapshot.is_text_box(), Some(true));
    assert_eq!(snapshot.style_identifier(), Some(22));
    assert_eq!(snapshot.placement_identifier(), Some(55));
    assert_eq!(snapshot.child_info_kind(), Some(1));
}

#[test]
fn unknown_fields_are_wire_checked_but_not_materialized() {
    let mut source = caption_info();
    source.extend(field_varint(1000, 9));
    let before = source.clone();
    assert_eq!(
        decode_caption_info(&source, options(&source))
            .expect("unknown caption info")
            .parent_identifier(),
        11
    );
    assert_eq!(source, before);
}

#[test]
fn required_chain_duplicates_and_wrong_wire_are_rejected() {
    assert_eq!(
        decode_caption_info(&[], options(&[]))
            .expect_err("missing super")
            .missing_required_field(),
        Some("TSA.CaptionInfoArchive.super")
    );
    let mut duplicate = caption_info();
    duplicate.extend(field_varint(CAPTION_INFO_KIND_FIELD, 2));
    assert_eq!(
        decode_caption_info(&duplicate, options(&duplicate))
            .expect_err("duplicate kind")
            .duplicate_singular_field(),
        Some("TSA.CaptionInfoArchive.childInfoKind")
    );
    let wrong_wire = field_bytes(CAPTION_INFO_KIND_FIELD, &[1]);
    assert!(decode_caption_info(&wrong_wire, options(&wrong_wire)).is_err());
}

#[test]
fn canonical_scalars_and_limits_fail_before_buffa() {
    let source = caption_info();
    let too_large = DecodeOptions::new(source.len() - 1, source.len(), source.len() * 16, 8);
    assert_eq!(
        decode_caption_info(&source, too_large)
            .expect_err("byte limit")
            .message_byte_limit_values(),
        Some((source.len(), source.len() - 1))
    );
    let mut noncanonical = source.clone();
    noncanonical.extend([0x80, 0x00]);
    assert_eq!(
        decode_caption_info(&noncanonical, options(&noncanonical))
            .expect_err("malformed unknown key")
            .noncanonical_reason(),
        Some("protobuf field key")
    );
    let bad_bool = caption_info_with_text_box(2);
    assert_eq!(
        decode_caption_info(&bad_bool, options(&bad_bool))
            .expect_err("noncanonical bool")
            .noncanonical_reason(),
        Some("bool scalar is not zero or one")
    );
}

#[test]
fn rewrite_remaps_selected_references_and_preserves_unknown_spans() {
    let mut source = caption_info();
    source.extend(field_varint(1000, 9));
    let before = source.clone();
    let remap = [
        (11, 1_u64 << 40),
        (22, 1_u64 << 41),
        (33, 1_u64 << 42),
        (44, 1_u64 << 43),
        (55, 1_u64 << 44),
    ];
    let rewrite_options = options(&source).with_max_output_bytes(source.len() * 8);
    let (rewritten, report) =
        rewrite_caption_info_with_report(&source, CaptionInfoWrite::new(&remap), rewrite_options)
            .expect("caption-info rewrite");
    assert_eq!(report.input_bytes(), source.len());
    assert_eq!(report.output_bytes(), rewritten.len());
    assert_eq!(report.references_rewritten(), 5);
    assert_eq!(source, before);
    let snapshot = decode_caption_info(&rewritten, options(&rewritten)).expect("readback");
    assert_eq!(snapshot.parent_identifier(), 1_u64 << 40);
    assert_eq!(snapshot.style_identifier(), Some(1_u64 << 41));
    assert_eq!(snapshot.deprecated_storage_identifier(), Some(1_u64 << 42));
    assert_eq!(snapshot.owned_storage_identifier(), Some(1_u64 << 43));
    assert_eq!(snapshot.placement_identifier(), Some(1_u64 << 44));
    assert!(
        rewritten
            .windows(field_varint(90, 7).len())
            .any(|window| window == field_varint(90, 7).as_slice())
    );
    assert!(
        rewritten
            .windows(field_varint(1000, 9).len())
            .any(|window| window == field_varint(1000, 9).as_slice())
    );
}

#[test]
fn matching_rewrite_is_exact_noop_and_output_limits_refuse_before_write() {
    let source = caption_info();
    let (rewritten, report) = rewrite_caption_info_with_report(
        &source,
        CaptionInfoWrite::new(&[(11, 11)]),
        options(&source),
    )
    .expect("no-op rewrite");
    assert_eq!(rewritten, source);
    assert_eq!(report.references_rewritten(), 0);

    let error = rewrite_caption_info_with_report(
        &source,
        CaptionInfoWrite::new(&[(11, 1_u64 << 40)]),
        options(&source),
    )
    .expect_err("output limit");
    assert!(error.output_limit_values().is_some());
    assert_eq!(source, caption_info());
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
    let source = caption_info();
    let write = CaptionInfoWrite::new(&[
        (11, 1_u64 << 40),
        (22, 1_u64 << 41),
        (33, 1_u64 << 42),
        (44, 1_u64 << 43),
        (55, 1_u64 << 44),
    ]);
    let (output_bytes, exact_work) = aggregate_rewrite_work(&source, write);

    let exact_options = DecodeOptions::new(source.len(), usize::MAX, exact_work, 8)
        .with_max_output_bytes(output_bytes);
    rewrite_caption_info_with_report(&source, write, exact_options)
        .expect("the exact aggregate work ceiling is inclusive");

    let below_options = DecodeOptions::new(source.len(), usize::MAX, exact_work - 1, 8)
        .with_max_output_bytes(output_bytes);
    let error = rewrite_caption_info_with_report(&source, write, below_options)
        .expect_err("one byte below aggregate work must fail");
    assert_eq!(
        error.work_limit_values(),
        Some((exact_work, exact_work - 1))
    );
}
