use super::{
    AxisTitleKind, AxisTitleSnapshot, AxisTitleWrite, DecodeLimit, DecodeOptions,
    WireResourceLimit, decode_axis_title, decode_axis_title_text, decode_visible_axis_title,
};

fn options(source: &[u8]) -> DecodeOptions {
    DecodeOptions::for_source(source)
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

fn field_text(number: u32, value: &[u8]) -> Vec<u8> {
    [
        varint((u64::from(number) << 3) | 2),
        varint(value.len() as u64),
        value.to_vec(),
    ]
    .concat()
}

#[test]
fn selected_fields_project_without_allocating_or_rewriting_source() {
    let mut source = field_varint(13, 1);
    source.extend(field_text(15, "Revenue 📈".as_bytes()));
    let unknown = field_varint(4000, 42);
    source.extend_from_slice(&unknown);
    let before = source.clone();
    let snapshot = decode_axis_title(&source, options(&source)).expect("title");
    assert_eq!(snapshot.title_visible(), Some(true));
    assert_eq!(snapshot.show_title(), Some(true));
    assert_eq!(snapshot.title(), Some("Revenue 📈"));
    assert_eq!(
        snapshot.visible_title(AxisTitleKind::Category),
        Some("Revenue 📈")
    );
    assert_eq!(snapshot.raw(), before.as_slice());
    assert_eq!(
        decode_axis_title_text(&source, options(&source)),
        Ok(Some("Revenue 📈"))
    );
    assert_eq!(
        decode_visible_axis_title(&source, options(&source)),
        Ok(Some("Revenue 📈"))
    );
    assert_eq!(source, before);
}

#[test]
fn absent_fields_are_exact_no_op_and_presence_is_retained() {
    let source = Vec::new();
    let snapshot = decode_axis_title(&source, options(&source)).expect("empty");
    assert_eq!(
        snapshot,
        AxisTitleSnapshot {
            title_visible: None,
            title: None,
            value_title_visible: None,
            value_title: None,
            raw: &[]
        }
    );
    assert_eq!(snapshot.visible_title(AxisTitleKind::Category), None);

    let hidden = field_varint(13, 0);
    let snapshot = decode_axis_title(&hidden, options(&hidden)).expect("hidden");
    assert_eq!(snapshot.title_visible(), Some(false));
    assert_eq!(snapshot.title(), None);
    assert_eq!(snapshot.visible_title(AxisTitleKind::Category), None);

    let visible_without_text = field_varint(13, 1);
    let snapshot = decode_axis_title(&visible_without_text, options(&visible_without_text))
        .expect("default empty title");
    assert_eq!(snapshot.title(), None);
    assert_eq!(snapshot.visible_title(AxisTitleKind::Category), Some(""));
}

#[test]
fn duplicate_wrong_wire_and_truncated_selected_fields_are_rejected() {
    let mut duplicate_visible = field_varint(13, 1);
    duplicate_visible.extend(field_varint(13, 0));
    assert_eq!(
        decode_axis_title(&duplicate_visible, options(&duplicate_visible))
            .expect_err("duplicate visible")
            .duplicate_singular_field(),
        Some("TSCH.Generated.ChartAxisNonStyleArchive.tschchartaxiscategoryshowtitle")
    );

    let mut duplicate_title = field_text(15, b"a");
    duplicate_title.extend(field_text(15, b"b"));
    assert_eq!(
        decode_axis_title(&duplicate_title, options(&duplicate_title))
            .expect_err("duplicate title")
            .duplicate_singular_field(),
        Some("TSCH.Generated.ChartAxisNonStyleArchive.tschchartaxiscategorytitle")
    );

    for source in [
        vec![0x6a, 0x01],       // field 13 with length-delimited wire type
        vec![0x7a, 0x02, b'a'], // field 15 with truncated payload
        vec![0x68],             // field 13 with truncated varint
    ] {
        assert!(
            decode_axis_title(&source, options(&source)).is_err(),
            "{source:?}"
        );
    }
}

#[test]
fn bool_utf8_and_canonical_wire_rules_are_enforced() {
    let bad_bool = field_varint(13, 2);
    assert_eq!(
        decode_axis_title(&bad_bool, options(&bad_bool))
            .expect_err("noncanonical bool")
            .noncanonical_reason(),
        Some("bool scalar is not zero or one")
    );

    let bad_utf8 = field_text(15, &[0xff]);
    assert_eq!(
        decode_axis_title(&bad_utf8, options(&bad_utf8))
            .expect_err("invalid UTF-8")
            .invalid_utf8_field(),
        Some("TSCH.Generated.ChartAxisNonStyleArchive.tschchartaxiscategorytitle")
    );

    let overlong_key = vec![0xe8, 0x00, 0x01];
    assert_eq!(
        decode_axis_title(&overlong_key, options(&overlong_key))
            .expect_err("overlong key")
            .noncanonical_reason(),
        Some("protobuf field key")
    );

    let overlong_length = vec![0x7a, 0x80, 0x00];
    assert_eq!(
        decode_axis_title(&overlong_length, options(&overlong_length))
            .expect_err("overlong length")
            .noncanonical_reason(),
        Some("length-delimited size")
    );
}

#[test]
fn finite_field_work_output_title_and_nesting_limits_are_observable() {
    let source = [field_varint(13, 1), field_text(15, b"abcd")].concat();
    assert_eq!(
        decode_axis_title(
            &source,
            DecodeOptions::new(source.len(), 1, source.len() * 8, 8),
        )
        .expect_err("field cap")
        .field_limit_values(),
        Some((2, 1))
    );
    assert_eq!(
        decode_axis_title(
            &source,
            DecodeOptions::new(source.len(), 8, source.len(), 8),
        )
        .expect_err("work cap")
        .work_limit_values(),
        Some((source.len() * 2, source.len()))
    );
    assert_eq!(
        decode_axis_title(
            &source,
            DecodeOptions::new(source.len(), 8, source.len() * 8, 8).with_max_output_bytes(3),
        )
        .expect_err("output cap")
        .output_limit_values(),
        Some((4, 3))
    );
    assert_eq!(
        decode_axis_title(
            &source,
            DecodeOptions::new(source.len(), 8, source.len() * 8, 8).with_max_title_bytes(3),
        )
        .expect_err("title cap")
        .title_limit_values(),
        Some((4, 3))
    );
    let nesting = vec![0x0b, 0x13, 0x14, 0x0c];
    let error = decode_axis_title(
        &nesting,
        DecodeOptions::new(nesting.len(), 8, nesting.len() * 8, 1),
    )
    .expect_err("nesting cap");
    assert_eq!(
        error.wire_resource_limit(),
        Some(WireResourceLimit::Nesting {
            observed: 2,
            maximum: 1,
        })
    );
}

#[test]
fn source_byte_and_configured_nesting_limits_fail_before_projection() {
    let source = field_varint(13, 1);
    assert_eq!(
        decode_axis_title(
            &source,
            DecodeOptions::new(source.len() - 1, 8, source.len() * 8, 8),
        )
        .expect_err("byte cap")
        .wire_resource_limit(),
        Some(WireResourceLimit::Bytes {
            observed: source.len(),
            maximum: source.len() - 1,
        })
    );
    let error = decode_axis_title(
        &source,
        DecodeOptions::new(source.len(), 8, source.len() * 8, 0),
    )
    .expect_err("zero nesting");
    assert_eq!(
        error.wire_resource_limit(),
        Some(WireResourceLimit::Nesting {
            observed: 0,
            maximum: 64,
        })
    );
}

#[test]
fn unknown_fields_are_wire_checked_but_not_materialized() {
    let mut source = field_varint(13, 1);
    source.extend([0x8a, 0x01, 0x01, 0xff]);
    let before = source.clone();
    let snapshot = decode_axis_title(&source, options(&source)).expect("unknown field");
    assert_eq!(snapshot.title_visible(), Some(true));
    assert_eq!(snapshot.raw(), before.as_slice());
    assert_eq!(source, before);

    let unknown_noncanonical = [0x8a, 0x81, 0x00, 0x01, 0xff];
    let error = decode_axis_title(&unknown_noncanonical, options(&unknown_noncanonical))
        .expect_err("noncanonical unknown key");
    assert_eq!(error.noncanonical_reason(), Some("protobuf field key"));
}

#[test]
fn rewrite_is_wire_local_exact_noop_and_preserves_unknown_spans() {
    let mut source = field_varint(4000, 7);
    source.extend(field_varint(13, 1));
    source.extend(field_text(15, b"old"));
    source.extend(field_varint(4001, 8));
    let original_unknowns = [source[0..4].to_vec(), source[source.len() - 4..].to_vec()];
    let options = DecodeOptions::new(1024, 128, 8192, 8)
        .with_max_output_bytes(1024)
        .with_max_title_bytes(128);

    let (noop, noop_report) = super::rewrite_axis_title_with_report(
        &source,
        AxisTitleWrite::new(Some(true), Some("old")),
        options,
    )
    .expect("exact no-op");
    assert_eq!(noop, source);
    assert!(!noop_report.changed());

    let (rewritten, report) = super::rewrite_axis_title_with_report(
        &source,
        AxisTitleWrite::new(Some(false), None),
        options,
    )
    .expect("wire-local rewrite");
    assert!(report.changed());
    assert_eq!(
        decode_axis_title(&rewritten, options)
            .expect("readback")
            .title_visible(),
        Some(false)
    );
    assert_eq!(
        decode_axis_title(&rewritten, options)
            .expect("readback")
            .title(),
        None
    );
    assert!(
        rewritten
            .windows(original_unknowns[0].len())
            .any(|window| { window == original_unknowns[0].as_slice() })
    );
    assert!(
        rewritten
            .windows(original_unknowns[1].len())
            .any(|window| { window == original_unknowns[1].as_slice() })
    );
}

#[test]
fn rewrite_appends_missing_selected_fields_and_enforces_output_limit() {
    let source = field_varint(4000, 7);
    let options = DecodeOptions::new(1024, 128, 8192, 8)
        .with_max_output_bytes(1024)
        .with_max_title_bytes(128);
    let rewritten = super::rewrite_axis_title(
        &source,
        AxisTitleWrite::new(Some(true), Some("new")),
        options,
    )
    .expect("append selected fields");
    assert_eq!(
        decode_axis_title(&rewritten, options)
            .expect("readback")
            .visible_title(AxisTitleKind::Category),
        Some("new")
    );
    assert!(rewritten.starts_with(&source));

    let capped = options.with_max_output_bytes(source.len());
    let expected_output = source.len() + field_varint(13, 1).len() + field_text(15, b"new").len();
    assert_eq!(
        super::rewrite_axis_title(
            &source,
            AxisTitleWrite::new(Some(true), Some("new")),
            capped,
        )
        .expect_err("output cap")
        .output_limit_values(),
        Some((expected_output, source.len()))
    );
}

#[test]
fn rewrite_replaces_selected_fields_in_place_and_keeps_unknown_order() {
    let source = [
        field_varint(4000, 7),
        field_text(15, b"old"),
        field_varint(4001, 8),
        field_varint(13, 0),
        field_varint(4002, 9),
    ]
    .concat();
    let options = DecodeOptions::new(1024, 128, 8192, 8)
        .with_max_output_bytes(1024)
        .with_max_title_bytes(128);

    let rewritten = super::rewrite_axis_title(
        &source,
        AxisTitleWrite::new(Some(true), Some("new")),
        options,
    )
    .expect("replace selected fields in place");
    let expected = [
        field_varint(4000, 7),
        field_text(15, b"new"),
        field_varint(4001, 8),
        field_varint(13, 1),
        field_varint(4002, 9),
    ]
    .concat();
    assert_eq!(rewritten, expected);
}

#[test]
fn rewrite_does_not_guess_removed_field_positions() {
    // These two distinct source layouts intentionally collapse to the same
    // clear result. No source-local rewrite can know whether field 15 used
    // to precede or follow field 13 after it has been removed.
    let before_visible = [
        field_text(15, b"old"),
        field_varint(4000, 7),
        field_varint(13, 1),
    ]
    .concat();
    let after_visible = [
        field_varint(4000, 7),
        field_varint(13, 1),
        field_text(15, b"old"),
    ]
    .concat();
    let options = DecodeOptions::new(1024, 128, 8192, 8)
        .with_max_output_bytes(1024)
        .with_max_title_bytes(128);

    let cleared_before = super::rewrite_axis_title(
        &before_visible,
        AxisTitleWrite::new(Some(false), None),
        options,
    )
    .expect("clear title from before-visible layout");
    let cleared_after = super::rewrite_axis_title(
        &after_visible,
        AxisTitleWrite::new(Some(false), None),
        options,
    )
    .expect("clear title from after-visible layout");
    assert_eq!(cleared_before, cleared_after);
    assert_eq!(
        cleared_before,
        [field_varint(4000, 7), field_varint(13, 0)].concat()
    );

    let restored = super::rewrite_axis_title(
        &cleared_before,
        AxisTitleWrite::new(Some(true), Some("old")),
        options,
    )
    .expect("restore selected semantics");
    // Missing fields append after the source spans in field-number order;
    // they must not be guessed back into one of the historical layouts.
    assert_eq!(restored, after_visible);
    assert_ne!(restored, before_visible);
}

#[test]
fn rewrite_clear_hidden_or_absent_stale_title_is_exact_noop() {
    let options = DecodeOptions::new(1024, 128, 8192, 8)
        .with_max_output_bytes(1024)
        .with_max_title_bytes(128);
    for source in [
        field_varint(13, 0),
        [field_varint(13, 0), field_text(15, b"stale")].concat(),
        field_text(15, b"stale"),
        Vec::new(),
    ] {
        let (rewritten, report) = super::rewrite_axis_title_with_report(
            &source,
            AxisTitleWrite::new(Some(false), None),
            options,
        )
        .expect("hidden/absent clear");
        assert_eq!(rewritten, source);
        assert!(!report.changed());
    }

    // A visible empty title is semantically present even when field 15 is
    // absent. Clearing and restoring that pair must retain the absence.
    let source = field_varint(13, 1);
    let cleared =
        super::rewrite_axis_title(&source, AxisTitleWrite::new(Some(false), None), options)
            .expect("clear visible title");
    let restored =
        super::rewrite_axis_title(&cleared, AxisTitleWrite::new(Some(true), None), options)
            .expect("restore visible empty title");
    assert_eq!(restored, source);
    assert_eq!(
        decode_axis_title(&restored, options)
            .expect("restored title")
            .visible_title(AxisTitleKind::Category),
        Some("")
    );
    assert_eq!(
        decode_axis_title(&restored, options)
            .expect("restored title")
            .title(),
        None
    );
}

#[test]
fn rewrite_limits_are_inclusive_and_title_limit_precedes_output_allocation() {
    let source = field_varint(4000, 7);
    let write = AxisTitleWrite::new(Some(true), Some("new"));
    let base = DecodeOptions::new(1024, 128, 8192, 8).with_max_title_bytes(128);
    let expected_output = source.len() + field_varint(13, 1).len() + field_text(15, b"new").len();

    let (_, report) = super::rewrite_axis_title_with_report(
        &source,
        write,
        base.with_max_output_bytes(expected_output),
    )
    .expect("inclusive output limit");
    assert_eq!(report.output_bytes(), expected_output);

    let output_error = super::rewrite_axis_title(
        &source,
        write,
        base.with_max_output_bytes(expected_output - 1),
    )
    .expect_err("max-minus-one output limit");
    assert_eq!(
        output_error.output_limit_values(),
        Some((expected_output, expected_output - 1))
    );

    let title_error = super::rewrite_axis_title(&source, write, base.with_max_title_bytes(2))
        .expect_err("title limit");
    assert_eq!(title_error.title_limit_values(), Some((3, 2)));
}

#[test]
fn rewrite_readback_accepts_larger_title_when_output_cap_allows_it() {
    let source = field_varint(13, 1);
    let title = "a title larger than the source";
    let write = AxisTitleWrite::new(Some(true), Some(title));
    let expected_output = [source.clone(), field_text(15, title.as_bytes())].concat();
    let options = DecodeOptions::new(source.len(), 128, 8192, 8)
        .with_max_output_bytes(expected_output.len())
        .with_max_title_bytes(title.len());

    let (rewritten, report) = super::rewrite_axis_title_with_report(&source, write, options)
        .expect("candidate larger than source fits output cap");
    assert_eq!(rewritten, expected_output);
    assert_eq!(report.output_bytes(), expected_output.len());
    let readback_options = DecodeOptions::new(expected_output.len(), 128, 8192, 8)
        .with_max_output_bytes(expected_output.len())
        .with_max_title_bytes(title.len());
    assert_eq!(
        decode_axis_title(&rewritten, readback_options)
            .expect("larger candidate readback")
            .title(),
        Some(title)
    );

    let capped = options.with_max_output_bytes(expected_output.len() - 1);
    let error = super::rewrite_axis_title(&source, write, capped)
        .expect_err("independent output cap must remain enforced");
    assert_eq!(
        error.output_limit_values(),
        Some((expected_output.len(), expected_output.len() - 1))
    );
}

#[test]
fn rewrite_work_budget_covers_sizing_emission_and_readback() {
    let source = [field_varint(13, 1), field_text(15, b"old")].concat();
    let write = AxisTitleWrite::new(Some(true), Some("new title"));
    let unconstrained = DecodeOptions::new(1024, usize::MAX, usize::MAX, 8)
        .with_max_output_bytes(1024)
        .with_max_title_bytes(128);
    let (output, report) = super::rewrite_axis_title_with_report(&source, write, unconstrained)
        .expect("rewrite with an unconstrained work budget");

    // A flat payload is charged once for source decode, once for sizing,
    // once for emission, and once for candidate readback. Each pass
    // charges two bytes per source byte for strict plus Buffa traversal.
    let expected_work = source.len() * 6 + output.len() * 2;
    assert_eq!(report.work_bytes(), expected_work);
    assert_eq!(report.fields(), 8);

    let exact = DecodeOptions::new(1024, usize::MAX, expected_work, 8)
        .with_max_output_bytes(output.len())
        // Source and candidate title bytes each fit this per-pass cap;
        // they must not be accumulated as one semantic title.
        .with_max_title_bytes(9);
    super::rewrite_axis_title_with_report(&source, write, exact)
        .expect("the exact aggregate work ceiling is inclusive");

    let exact_fields = DecodeOptions::new(1024, 8, usize::MAX, 8)
        .with_max_output_bytes(output.len())
        .with_max_title_bytes(9);
    super::rewrite_axis_title_with_report(&source, write, exact_fields)
        .expect("the exact aggregate field ceiling is inclusive");

    let below_fields = DecodeOptions::new(1024, 7, usize::MAX, 8)
        .with_max_output_bytes(output.len())
        .with_max_title_bytes(9);
    let field_error = super::rewrite_axis_title_with_report(&source, write, below_fields)
        .expect_err("one field below aggregate accounting must fail");
    assert_eq!(field_error.field_limit_values(), Some((8, 7)));

    let below = DecodeOptions::new(1024, usize::MAX, expected_work - 1, 8)
        .with_max_output_bytes(output.len())
        .with_max_title_bytes(9);
    let error = super::rewrite_axis_title_with_report(&source, write, below)
        .expect_err("one byte below aggregate work must fail");
    assert_eq!(
        error.work_limit_values(),
        Some((expected_work, expected_work - 1))
    );
    assert_eq!(
        source,
        [field_varint(13, 1), field_text(15, b"old")].concat()
    );
}

#[test]
fn rewrite_matching_semantics_still_preflight_duplicates_and_unknown_wire() {
    let mut duplicate = field_varint(13, 1);
    duplicate.extend(field_varint(13, 1));
    let duplicate_error = super::rewrite_axis_title(
        &duplicate,
        AxisTitleWrite::new(Some(true), None),
        options(&duplicate),
    )
    .expect_err("duplicate selected field");
    assert_eq!(
        duplicate_error.duplicate_singular_field(),
        Some("TSCH.Generated.ChartAxisNonStyleArchive.tschchartaxiscategoryshowtitle")
    );

    let unknown_noncanonical = [field_varint(13, 1), vec![0x8a, 0x81, 0x00, 0x01, 0xff]].concat();
    let unknown_error = super::rewrite_axis_title(
        &unknown_noncanonical,
        AxisTitleWrite::new(Some(true), None),
        options(&unknown_noncanonical),
    )
    .expect_err("malformed unknown field");
    assert_eq!(
        unknown_error.noncanonical_reason(),
        Some("protobuf field key")
    );
}

#[test]
fn unknown_groups_are_counted_preserved_and_depth_limited() {
    let mut source = vec![0x53]; // field 10, start group
    source.extend(field_varint(4000, 7));
    source.push(0x54); // field 10, end group
    source.extend(field_varint(13, 1));
    // A rewrite charges the source preflight, sizing scan, emission scan,
    // and candidate readback against one aggregate field budget. The
    // group contributes three visits plus the selected field per pass.
    let options = DecodeOptions::new(source.len(), 16, source.len() * 8, 2)
        .with_max_output_bytes(1024)
        .with_max_title_bytes(128);

    let (_, report) =
        super::decode_axis_title_with_report(&source, options).expect("matched unknown group");
    assert_eq!(report.fields(), 4);
    assert_eq!(report.max_depth(), 2);

    let rewritten =
        super::rewrite_axis_title(&source, AxisTitleWrite::new(Some(false), None), options)
            .expect("preserve unknown group");
    assert_eq!(&rewritten[..source.len() - 2], &source[..source.len() - 2]);

    let error = decode_axis_title(
        &source,
        DecodeOptions::new(source.len(), 8, source.len() * 8, 1),
    )
    .expect_err("group nesting limit");
    assert_eq!(
        error.wire_resource_limit(),
        Some(WireResourceLimit::Nesting {
            observed: 2,
            maximum: 1,
        })
    );
}

#[test]
fn output_reservation_reports_capacity_overflow_without_partial_output() {
    let error = super::reserve_output(usize::MAX).expect_err("capacity overflow");
    assert_eq!(error.allocation_amount(), Some(usize::MAX));
}

#[test]
fn output_reservation_enforces_exact_capacity_or_typed_allocation_error() {
    match super::reserve_output(17) {
        Ok(output) => assert_eq!(output.capacity(), 17),
        Err(error) => assert_eq!(error.allocation_amount(), Some(17)),
    }
}

#[test]
fn resource_limit_enum_maps_all_focused_classes() {
    let source = field_text(15, b"x");
    let error = decode_axis_title(
        &source,
        DecodeOptions::new(source.len(), 8, source.len() * 8, 8).with_max_title_bytes(0),
    )
    .expect_err("title limit");
    assert_eq!(
        error.resource_limit(),
        Some(DecodeLimit::Title {
            observed: 1,
            maximum: 0,
        })
    );
}

#[test]
fn preserve_write_updates_only_the_selected_axis() {
    let source = [
        field_varint(4000, 7),
        field_varint(14, 1),
        field_text(15, b"old category"),
        field_varint(13, 1),
        field_text(16, b"untouched value"),
        field_varint(4001, 8),
    ]
    .concat();
    let options = DecodeOptions::new(1024, 128, 8192, 8)
        .with_max_output_bytes(1024)
        .with_max_title_bytes(128);
    let rewritten = super::rewrite_axis_title(
        &source,
        AxisTitleWrite::preserve().with_title(AxisTitleKind::Category, Some("new category")),
        options,
    )
    .expect("category-only rewrite");
    let expected = [
        field_varint(4000, 7),
        field_varint(14, 1),
        field_text(15, b"new category"),
        field_varint(13, 1),
        field_text(16, b"untouched value"),
        field_varint(4001, 8),
    ]
    .concat();
    assert_eq!(rewritten, expected);
    let snapshot = decode_axis_title(&rewritten, options).expect("dual-axis readback");
    assert_eq!(
        snapshot.visible_title(AxisTitleKind::Category),
        Some("new category")
    );
    assert_eq!(
        snapshot.visible_title(AxisTitleKind::Value),
        Some("untouched value")
    );
    assert_eq!(snapshot.value_title_visible(), Some(true));
    assert_eq!(snapshot.value_title(), Some("untouched value"));
}

#[test]
fn value_clear_removes_only_value_text_and_absent_clear_is_exact_noop() {
    let source = [
        field_text(15, b"category"),
        field_varint(14, 1),
        field_varint(4000, 7),
        field_text(16, b"value"),
        field_varint(13, 1),
    ]
    .concat();
    let options = DecodeOptions::new(1024, 128, 8192, 8)
        .with_max_output_bytes(1024)
        .with_max_title_bytes(128);
    let cleared = super::rewrite_axis_title(
        &source,
        AxisTitleWrite::preserve().with_title(AxisTitleKind::Value, None),
        options,
    )
    .expect("clear value title");
    assert_eq!(
        cleared,
        [
            field_text(15, b"category"),
            field_varint(14, 0),
            field_varint(4000, 7),
            field_varint(13, 1),
        ]
        .concat()
    );
    let snapshot = decode_axis_title(&cleared, options).expect("cleared readback");
    assert_eq!(
        snapshot.visible_title(AxisTitleKind::Category),
        Some("category")
    );
    assert_eq!(snapshot.visible_title(AxisTitleKind::Value), None);

    let absent = [field_varint(13, 1), field_text(15, b"category")].concat();
    let (noop, report) = super::rewrite_axis_title_with_report(
        &absent,
        AxisTitleWrite::preserve().with_title(AxisTitleKind::Value, None),
        options,
    )
    .expect("absent value clear");
    assert_eq!(noop, absent);
    assert!(!report.changed());
}

#[test]
fn prepared_rewrite_is_exact_and_each_execution_ceiling_rejects_max_minus_one() {
    let source = [
        field_varint(13, 1),
        field_text(15, b"category"),
        field_varint(14, 1),
        field_text(16, b"value"),
    ]
    .concat();
    let write =
        AxisTitleWrite::preserve().with_title(AxisTitleKind::Category, Some("longer category"));
    let options = DecodeOptions::new(1024, 128, 8192, 8)
        .with_max_output_bytes(1024)
        .with_max_title_bytes(128)
        .with_max_allocations(8)
        .with_max_retained_bytes(2048)
        .with_max_scratch_bytes(1024);
    let prepared = super::prepare_axis_title_rewrite(&source, write, options)
        .expect("prepare bounded rewrite");
    assert_eq!(prepared.prepare_report().fields(), 4);
    let requirements = prepared.execution_requirements();
    let output = prepared
        .execute(requirements.exact())
        .expect("execute exact requirements");
    assert_eq!(output.report().fields(), requirements.fields);
    assert_eq!(output.report().work_bytes(), requirements.work_bytes);
    assert_eq!(output.report().allocations(), requirements.allocations);
    assert_eq!(
        output.report().retained_bytes(),
        requirements.retained_bytes
    );
    assert_eq!(output.report().scratch_bytes(), requirements.scratch_bytes);

    let limits = [
        requirements
            .exact()
            .with_output_bytes(requirements.output_bytes - 1),
        requirements.exact().with_fields(requirements.fields - 1),
        requirements
            .exact()
            .with_work_bytes(requirements.work_bytes - 1),
        requirements
            .exact()
            .with_allocations(requirements.allocations - 1),
        requirements
            .exact()
            .with_retained_bytes(requirements.retained_bytes - 1),
        requirements
            .exact()
            .with_scratch_bytes(requirements.scratch_bytes - 1),
    ];
    for limit in limits {
        let error = super::prepare_axis_title_rewrite(&source, write, options)
            .expect("re-prepare one-shot plan")
            .execute(limit)
            .expect_err("max-minus-one execution ceiling");
        assert!(error.resource_limit().is_some());
    }
}
