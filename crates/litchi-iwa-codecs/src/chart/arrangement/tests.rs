use super::{
    ChartArrangementWrite, DecodeLimit, DecodeOptions, WireResourceLimit, decode_chart_arrangement,
    prepare_chart_arrangement_rewrite, rewrite_chart_arrangement,
    rewrite_chart_arrangement_with_report,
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
        varint(u64::from(number) << 3 | 2),
        varint(value.len() as u64),
        value.to_vec(),
    ]
    .concat()
}

fn chart(drawable: &[u8]) -> Vec<u8> {
    field_bytes(1, drawable)
}

fn options(source: &[u8]) -> DecodeOptions {
    DecodeOptions::for_source(source)
}

#[test]
fn generated_chart_drawable_wire_matches_the_strict_projection() {
    use buffa::Message as _;
    use litchi_iwa_protos::{tsch, tsd};

    for locked in [None, Some(false), Some(true)] {
        for constrained in [None, Some(false), Some(true)] {
            let drawable = tsd::DrawableArchive {
                locked,
                aspect_ratio_locked: constrained,
                ..Default::default()
            };
            let source = tsch::ChartDrawableArchive {
                super_: Some(drawable),
            }
            .encode_to_vec();
            let snapshot =
                decode_chart_arrangement(&source, options(&source)).expect("arrangement");
            assert!(snapshot.has_drawable());
            assert_eq!(snapshot.locked(), locked);
            assert_eq!(snapshot.constrain_proportions(), constrained);
            assert_eq!(snapshot.is_locked(), locked.unwrap_or(false));
            assert_eq!(snapshot.is_constrained(), constrained.unwrap_or(false));
            assert_eq!(snapshot.raw(), source.as_slice());
        }
    }
}

#[test]
fn absent_super_and_controls_follow_native_false_defaults() {
    let source = field_varint(4000, 9);
    let snapshot = decode_chart_arrangement(&source, options(&source)).expect("arrangement");
    assert!(!snapshot.has_drawable());
    assert_eq!(snapshot.locked(), None);
    assert_eq!(snapshot.constrain_proportions(), None);
    assert!(!snapshot.is_locked());
    assert!(!snapshot.is_constrained());

    let drawable = field_varint(4000, 10);
    let source = chart(&drawable);
    let snapshot = decode_chart_arrangement(&source, options(&source)).expect("empty drawable");
    assert!(snapshot.has_drawable());
    assert_eq!(snapshot.locked(), None);
    assert_eq!(snapshot.constrain_proportions(), None);
}

#[test]
fn duplicate_root_and_nested_singular_fields_are_rejected() {
    let drawable = field_varint(5, 1);
    let duplicate_root = [chart(&drawable), chart(&drawable)].concat();
    let error = decode_chart_arrangement(&duplicate_root, options(&duplicate_root))
        .expect_err("duplicate root super");
    assert_eq!(
        error.duplicate_singular_field(),
        Some("TSCH.ChartDrawableArchive.super")
    );

    let duplicate_locked = [field_varint(5, 1), field_varint(5, 0)].concat();
    let source = chart(&duplicate_locked);
    let error = decode_chart_arrangement(&source, options(&source)).expect_err("duplicate lock");
    assert_eq!(
        error.duplicate_singular_field(),
        Some("TSD.DrawableArchive.locked")
    );
}

#[test]
fn selected_wrong_wire_and_noncanonical_boolean_values_fail_closed() {
    let wrong_root_wire = field_varint(1, 1);
    assert!(decode_chart_arrangement(&wrong_root_wire, options(&wrong_root_wire)).is_err());

    let wrong_locked_wire = chart(&field_bytes(5, &[1]));
    assert!(decode_chart_arrangement(&wrong_locked_wire, options(&wrong_locked_wire)).is_err());

    for value in [2, 127, u64::MAX] {
        let source = chart(&field_varint(5, value));
        let error =
            decode_chart_arrangement(&source, options(&source)).expect_err("noncanonical bool");
        assert_eq!(
            error.noncanonical_reason(),
            Some("bool scalar is not zero or one")
        );
    }
}

#[test]
fn unknown_fields_and_groups_are_checked_and_preserved() {
    let mut drawable = vec![0x53]; // unknown field 10 start-group
    drawable.extend(field_varint(4000, 77));
    drawable.push(0x54); // field 10 end-group
    drawable.extend(field_varint(5, 0));
    drawable.extend(field_varint(7, 1));
    let mut source = chart(&drawable);
    source.extend(field_varint(4001, 88));

    let snapshot = decode_chart_arrangement(&source, options(&source)).expect("unknowns");
    assert_eq!(snapshot.locked(), Some(false));
    assert_eq!(snapshot.constrain_proportions(), Some(true));

    let rewritten = rewrite_chart_arrangement(
        &source,
        ChartArrangementWrite::new(true, false),
        DecodeOptions::new(1024, 128, 16 * 1024, 3).with_max_output_bytes(1024),
    )
    .expect("rewrite");
    assert!(
        rewritten
            .windows(3)
            .any(|window| window == [0x53, 0x80, 0xfa])
    );
    assert!(
        rewritten
            .windows(3)
            .any(|window| window == [0x88, 0xfa, 0x01])
    );
    let changed = decode_chart_arrangement(&rewritten, options(&rewritten)).expect("changed");
    assert_eq!(changed.locked(), Some(true));
    assert_eq!(changed.constrain_proportions(), Some(false));

    let error =
        decode_chart_arrangement(&source, DecodeOptions::new(source.len(), 128, 16 * 1024, 1))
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
fn rewrite_replaces_appends_clears_and_preserves_absent_false() {
    let drawable = [
        field_varint(4000, 4),
        field_varint(5, 0),
        field_varint(7, 1),
    ]
    .concat();
    let source = [chart(&drawable), field_varint(4001, 5)].concat();
    let rewritten = rewrite_chart_arrangement(
        &source,
        ChartArrangementWrite::new(true, false),
        DecodeOptions::new(1024, 128, 16 * 1024, 8).with_max_output_bytes(1024),
    )
    .expect("replace");
    let snapshot = decode_chart_arrangement(&rewritten, options(&rewritten)).expect("replace");
    assert_eq!(snapshot.locked(), Some(true));
    assert_eq!(snapshot.constrain_proportions(), Some(false));
    assert!(rewritten.ends_with(&field_varint(4001, 5)));

    let absent = field_varint(4000, 9);
    let effective_false = rewrite_chart_arrangement(
        &absent,
        ChartArrangementWrite::new(false, false),
        options(&absent),
    )
    .expect("semantic false no-op");
    assert_eq!(effective_false, absent);

    let explicit_false = rewrite_chart_arrangement(
        &absent,
        ChartArrangementWrite::explicit(Some(false), Some(false)),
        DecodeOptions::new(1024, 128, 16 * 1024, 8).with_max_output_bytes(1024),
    )
    .expect("explicit false");
    let explicit_snapshot =
        decode_chart_arrangement(&explicit_false, options(&explicit_false)).expect("explicit");
    assert_eq!(explicit_snapshot.locked(), Some(false));
    assert_eq!(explicit_snapshot.constrain_proportions(), Some(false));

    let cleared = rewrite_chart_arrangement(
        &source,
        ChartArrangementWrite::clear(),
        DecodeOptions::new(1024, 128, 16 * 1024, 8).with_max_output_bytes(1024),
    )
    .expect("clear");
    let cleared_snapshot = decode_chart_arrangement(&cleared, options(&cleared)).expect("clear");
    assert_eq!(cleared_snapshot.locked(), None);
    assert_eq!(cleared_snapshot.constrain_proportions(), None);
}

#[test]
fn prepared_rewrite_reports_requirements_and_executes_at_exact_limits() {
    let source = chart(&[field_varint(5, 0), field_varint(4000, 2)].concat());
    let policy = DecodeOptions::new(1024, 128, 16 * 1024, 8)
        .with_max_output_bytes(1024)
        .with_max_retained_bytes(2048)
        .with_max_scratch_bytes(1024);
    let prepared =
        prepare_chart_arrangement_rewrite(&source, ChartArrangementWrite::new(true, true), policy)
            .expect("prepare");
    let requirements = prepared.execution_requirements();
    assert!(requirements.output_bytes >= source.len());
    assert_eq!(requirements.allocations, 1);
    let output = prepared.execute(requirements.exact()).expect("execute");
    assert_eq!(
        decode_chart_arrangement(output.output(), options(output.output()))
            .expect("readback")
            .locked(),
        Some(true)
    );
    assert!(output.report().changed());
}

#[test]
fn no_op_is_source_exact_and_rewrite_limits_fail_before_publication() {
    let source = chart(&[field_varint(5, 1), field_varint(7, 0)].concat());
    let (noop, report) = rewrite_chart_arrangement_with_report(
        &source,
        ChartArrangementWrite::new(true, false),
        options(&source),
    )
    .expect("no-op");
    assert_eq!(noop, source);
    assert!(!report.changed());

    let permissive = DecodeOptions::new(1024, 1024, 64 * 1024, 8)
        .with_max_output_bytes(1024)
        .with_max_retained_bytes(4096)
        .with_max_scratch_bytes(2048);
    let (_, report) = rewrite_chart_arrangement_with_report(
        &source,
        ChartArrangementWrite::new(false, true),
        permissive,
    )
    .expect("permissive");

    let fields_below = permissive.with_max_fields(report.fields() - 1);
    let error = rewrite_chart_arrangement(
        &source,
        ChartArrangementWrite::new(false, true),
        fields_below,
    )
    .expect_err("field cap");
    assert!(matches!(
        error.resource_limit(),
        Some(DecodeLimit::Fields { .. })
    ));

    let work_below = permissive.with_max_work_bytes(report.work_bytes() - 1);
    let error =
        rewrite_chart_arrangement(&source, ChartArrangementWrite::new(false, true), work_below)
            .expect_err("work cap");
    assert!(matches!(
        error.resource_limit(),
        Some(DecodeLimit::Work { .. })
    ));
    assert_eq!(
        source,
        chart(&[field_varint(5, 1), field_varint(7, 0)].concat())
    );
}

#[test]
fn output_and_allocation_limits_are_bounded() {
    let source = chart(&field_varint(5, 0));
    let error = rewrite_chart_arrangement(
        &source,
        ChartArrangementWrite::new(true, true),
        DecodeOptions::new(1024, 128, 16 * 1024, 8).with_max_output_bytes(source.len()),
    )
    .expect_err("output cap");
    assert!(matches!(
        error.resource_limit(),
        Some(DecodeLimit::Output { .. })
    ));

    let error = super::reserve_output(usize::MAX).expect_err("allocation cap");
    assert_eq!(error.allocation_amount(), Some(usize::MAX));
}
