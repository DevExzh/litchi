use super::{
    ChartLegendVisibilityWrite, DecodeLimit, DecodeOptions, WireResourceLimit,
    decode_chart_legend_visibility, prepare_chart_legend_visibility_rewrite,
    rewrite_chart_legend_visibility, rewrite_chart_legend_visibility_with_report,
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

fn options(source: &[u8]) -> DecodeOptions {
    DecodeOptions::for_source(source)
}

#[test]
fn absent_legend_is_false_without_allocating_or_rewriting_source() {
    let source = field_varint(4000, 7);
    let snapshot = decode_chart_legend_visibility(&source, options(&source)).expect("legend");
    assert_eq!(snapshot.visible(), None);
    assert!(!snapshot.is_visible());
    assert_eq!(snapshot.show_legend(), None);
    assert_eq!(snapshot.raw(), source.as_slice());
    let (output, report) = rewrite_chart_legend_visibility_with_report(
        &source,
        ChartLegendVisibilityWrite::new(false),
        options(&source),
    )
    .expect("semantic no-op");
    assert_eq!(output, source);
    assert!(!report.changed());
    assert_eq!(report.allocations(), 1);
}

#[test]
fn explicit_values_decode_and_preserve_presence() {
    let hidden = field_varint(20, 0);
    let hidden_snapshot =
        decode_chart_legend_visibility(&hidden, options(&hidden)).expect("hidden");
    assert_eq!(hidden_snapshot.visible(), Some(false));
    assert!(!hidden_snapshot.is_visible());

    let visible = field_varint(20, 1);
    let visible_snapshot =
        decode_chart_legend_visibility(&visible, options(&visible)).expect("visible");
    assert_eq!(visible_snapshot.visible(), Some(true));
    assert!(visible_snapshot.is_visible());
}

#[test]
fn native_chart_non_style_archive_is_the_field_20_oracle() {
    use buffa::Message as _;
    use litchi_iwa_protos::tsch::generated::ChartNonStyleArchive;

    for expected in [None, Some(false), Some(true)] {
        let native = ChartNonStyleArchive {
            tschchartinfodefaultshowlegend: expected,
            ..Default::default()
        };
        let source = native.encode_to_vec();
        let expected_wire = expected.map_or_else(Vec::new, |value| field_varint(20, value.into()));
        assert_eq!(source, expected_wire);

        let snapshot = decode_chart_legend_visibility(&source, options(&source)).expect("oracle");
        assert_eq!(snapshot.visible(), expected);
        assert_eq!(snapshot.is_visible(), expected.unwrap_or(false));
        let decoded =
            ChartNonStyleArchive::decode_from_slice(source.as_slice()).expect("native oracle");
        assert_eq!(decoded.tschchartinfodefaultshowlegend, expected);
    }
}

#[test]
fn noncanonical_field_key_is_rejected() {
    let source = [0xa0, 0x81, 0x00, 0x01];
    let error =
        decode_chart_legend_visibility(&source, options(&source)).expect_err("overlong field key");
    assert_eq!(error.noncanonical_reason(), Some("protobuf field key"));
}

#[test]
fn zero_field_number_is_rejected() {
    let source = [0x00];
    let error =
        decode_chart_legend_visibility(&source, options(&source)).expect_err("field number zero");
    assert_eq!(error.to_string(), "invalid field number");
}

#[test]
fn truncated_length_delimited_value_is_rejected() {
    let source = [0xa2, 0x01, 0x04, 0xde, 0xad];
    let error = decode_chart_legend_visibility(&source, options(&source))
        .expect_err("truncated length-delimited value");
    assert_eq!(error.to_string(), "unexpected end of buffer");
}

#[test]
fn unterminated_and_mismatched_groups_are_rejected() {
    let unterminated = [0x53];
    let error = decode_chart_legend_visibility(&unterminated, options(&unterminated))
        .expect_err("unterminated group");
    assert_eq!(error.to_string(), "unexpected end of buffer");

    let mismatched = [0x53, 0x5c];
    let error = decode_chart_legend_visibility(&mismatched, options(&mismatched))
        .expect_err("mismatched group");
    assert_eq!(error.to_string(), "invalid end-group tag: field number 11");
}

#[test]
fn duplicate_wrong_wire_noncanonical_and_truncated_fields_fail_closed() {
    let duplicate = [field_varint(20, 1), field_varint(20, 0)].concat();
    let error = decode_chart_legend_visibility(&duplicate, options(&duplicate))
        .expect_err("duplicate field");
    assert!(error.duplicate_singular_field().is_some());

    for source in [
        vec![0xa2, 0x01, 0x01, 0x00], // field 20, length-delimited wire
        vec![0xa0, 0x81, 0x00, 0x01], // overlong field key
        vec![0xa0, 0x01],             // truncated bool value
        vec![0xa0, 0x01, 0x02],       // noncanonical bool value
    ] {
        assert!(
            decode_chart_legend_visibility(&source, options(&source)).is_err(),
            "{source:?}"
        );
    }
}

#[test]
fn unknown_fields_and_groups_are_checked_preserved_and_depth_limited() {
    let mut source = vec![0x53]; // field 10 start group
    source.extend(field_varint(4000, 7));
    source.push(0x54); // field 10 end group
    source.extend(field_varint(20, 1));
    let snapshot = decode_chart_legend_visibility(&source, options(&source)).expect("group");
    assert!(snapshot.is_visible());

    let rewritten = rewrite_chart_legend_visibility(
        &source,
        ChartLegendVisibilityWrite::new(false),
        DecodeOptions::new(source.len(), 16, source.len() * 16, 2)
            .with_max_output_bytes(source.len())
            .with_max_retained_bytes(source.len() * 2),
    )
    .expect("preserve group");
    assert_eq!(&rewritten[..source.len() - 2], &source[..source.len() - 2]);
    assert_eq!(rewritten.last(), Some(&0x00));

    let error = decode_chart_legend_visibility(
        &source,
        DecodeOptions::new(source.len(), 16, source.len() * 8, 1),
    )
    .expect_err("depth cap");
    assert_eq!(
        error.wire_resource_limit(),
        Some(WireResourceLimit::Nesting {
            observed: 2,
            maximum: 1,
        })
    );
}

#[test]
fn rewrite_replaces_in_place_appends_missing_and_supports_clear() {
    let source = [
        field_varint(4000, 7),
        field_varint(20, 0),
        field_varint(4001, 8),
    ]
    .concat();
    let rewritten = rewrite_chart_legend_visibility(
        &source,
        ChartLegendVisibilityWrite::new(true),
        DecodeOptions::new(1024, 128, 8192, 8).with_max_output_bytes(1024),
    )
    .expect("replace");
    assert_eq!(
        rewritten,
        [
            field_varint(4000, 7),
            field_varint(20, 1),
            field_varint(4001, 8)
        ]
        .concat()
    );

    let absent = field_varint(4000, 7);
    let appended = rewrite_chart_legend_visibility(
        &absent,
        ChartLegendVisibilityWrite::new(true),
        DecodeOptions::new(1024, 128, 8192, 8).with_max_output_bytes(1024),
    )
    .expect("append");
    assert!(appended.starts_with(&absent));
    assert!(appended.ends_with(&field_varint(20, 1)));

    let effective_false = rewrite_chart_legend_visibility(
        &absent,
        ChartLegendVisibilityWrite::new(false),
        DecodeOptions::new(1024, 128, 8192, 8).with_max_output_bytes(1024),
    )
    .expect("preserve effective false");
    assert_eq!(effective_false, absent);

    let explicit_false = rewrite_chart_legend_visibility(
        &absent,
        ChartLegendVisibilityWrite::explicit(Some(false)),
        DecodeOptions::new(1024, 128, 8192, 8).with_max_output_bytes(1024),
    )
    .expect("append explicit false");
    assert!(explicit_false.starts_with(&absent));
    assert!(explicit_false.ends_with(&field_varint(20, 0)));
    assert_eq!(
        decode_chart_legend_visibility(&explicit_false, options(&explicit_false))
            .expect("decode explicit false")
            .visible(),
        Some(false)
    );

    let cleared = rewrite_chart_legend_visibility(
        &source,
        ChartLegendVisibilityWrite::clear(),
        DecodeOptions::new(1024, 128, 8192, 8).with_max_output_bytes(1024),
    )
    .expect("clear");
    assert_eq!(
        cleared,
        [field_varint(4000, 7), field_varint(4001, 8)].concat()
    );
}

#[test]
fn prepared_rewrite_reports_requirements_before_allocation() {
    let source = [field_varint(4000, 7), field_varint(20, 0)].concat();
    let options = DecodeOptions::new(1024, 128, 8192, 8).with_max_output_bytes(1024);
    let prepared = prepare_chart_legend_visibility_rewrite(
        &source,
        ChartLegendVisibilityWrite::new(true),
        options,
    )
    .expect("prepare");
    let requirements = prepared.execution_requirements();
    assert_eq!(requirements.output_bytes, source.len());
    assert_eq!(requirements.allocations, 1);
    assert_eq!(requirements.retained_bytes, source.len() * 2);
    let output = prepared.execute(requirements.exact()).expect("execute");
    assert!(output.report().changed());
    assert_eq!(
        output.output(),
        [field_varint(4000, 7), field_varint(20, 1)].concat()
    );
}

#[test]
fn work_and_output_limits_are_inclusive_and_atomic() {
    let source = [field_varint(20, 0), field_varint(4000, 7)].concat();
    let target = rewrite_chart_legend_visibility_with_report(
        &source,
        ChartLegendVisibilityWrite::new(true),
        DecodeOptions::new(1024, MAX_LIMIT, MAX_LIMIT, 8)
            .with_max_output_bytes(1024)
            .with_max_retained_bytes(1024),
    )
    .expect("unconstrained");
    let output = target.0;
    let report = target.1;
    let exact = DecodeOptions::new(1024, MAX_LIMIT, report.work_bytes(), 8)
        .with_max_output_bytes(output.len())
        .with_max_retained_bytes(source.len() + output.len());
    rewrite_chart_legend_visibility(&source, ChartLegendVisibilityWrite::new(true), exact)
        .expect("inclusive work");
    let below = DecodeOptions::new(1024, MAX_LIMIT, report.work_bytes() - 1, 8)
        .with_max_output_bytes(output.len())
        .with_max_retained_bytes(source.len() + output.len());
    let error =
        rewrite_chart_legend_visibility(&source, ChartLegendVisibilityWrite::new(true), below)
            .expect_err("work cap");
    assert!(matches!(
        error.resource_limit(),
        Some(DecodeLimit::Work { .. })
    ));
    assert_eq!(
        source,
        [field_varint(20, 0), field_varint(4000, 7)].concat()
    );
}

#[test]
fn allocation_reservation_is_bounded() {
    let error = super::reserve_output(usize::MAX).expect_err("allocation cap");
    assert_eq!(error.allocation_amount(), Some(usize::MAX));
}

const MAX_LIMIT: usize = 64 * 1024 * 1024;
