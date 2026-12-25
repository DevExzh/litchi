use super::*;

fn options() -> DecodeOptions {
    DecodeOptions::new(
        64 * 1024,
        128 * 1024,
        16 * 1024,
        512 * 1024,
        64,
        128,
        128,
        16 * 1024,
    )
}

fn number_write<'a>(
    pattern: &'a str,
    conditions: &'a [CustomConditionWrite<'a>],
) -> CustomFormatWrite<'a, 'a> {
    CustomFormatWrite::new(
        "Custom",
        NATIVE_CUSTOM_NUMBER_FORMAT_TYPE,
        FormatStructWrite::new(NATIVE_CUSTOM_NUMBER_FORMAT_TYPE, pattern),
        conditions,
    )
}

fn canonical_number() -> Vec<u8> {
    let conditions: &[CustomConditionWrite<'_>] = &[];
    canonical_custom_format(number_write("#,##0.00", conditions), options())
        .expect("canonical custom")
        .into_bytes()
}

#[test]
fn canonical_archive_roundtrips_selected_shape_and_borrows_pattern() {
    let source = canonical_number();
    let snapshot = decode_custom_format(&source, options()).expect("custom archive");
    assert_eq!(snapshot.name(), "Custom");
    assert_eq!(snapshot.format_type(), NATIVE_CUSTOM_NUMBER_FORMAT_TYPE);
    assert_eq!(snapshot.default_format().pattern(), "#,##0.00");
    assert!(
        snapshot
            .raw()
            .as_ptr_range()
            .contains(&snapshot.name().as_ptr())
    );
    assert!(
        snapshot
            .raw()
            .as_ptr_range()
            .contains(&snapshot.default_format().pattern().as_ptr())
    );
}

#[test]
fn list_streams_parallel_entries_and_rejects_count_mismatch() {
    let uuid = Uuid::new(1, 2);
    let uuids = [uuid];
    let formats = [number_write("#,##0.00", &[])];
    let list = CustomFormatListWrite::new(&uuids, &formats);
    let source = canonical_custom_format_list(list, options())
        .expect("canonical list")
        .into_bytes();
    let snapshot = decode_custom_format_list(&source, options()).expect("list");
    let entries = snapshot
        .entries()
        .collect::<Result<Vec<_>, _>>()
        .expect("entries");
    assert_eq!(entries.len(), 1);
    assert_eq!(entries[0].uuid(), uuid);
    assert_eq!(
        entries[0].custom_format().default_format().pattern(),
        "#,##0.00"
    );
    let mut mismatch = source;
    mismatch.extend_from_slice(&[0x0a, 0x02, 0x08, 0x01]);
    assert!(decode_custom_format_list(&mismatch, options()).is_err());
}

#[test]
fn list_rejects_zero_and_duplicate_uuid_keys() {
    let uuids = [Uuid::new(1, 2)];
    let formats = [number_write("#,##0.00", &[])];
    let source =
        canonical_custom_format_list(CustomFormatListWrite::new(&uuids, &formats), options())
            .expect("canonical list")
            .into_bytes();
    // The canonical UUID envelope is the first six bytes.  A zero key is
    // invalid even when the parallel archive remains well formed.
    let mut zero = source.clone();
    zero[3] = 0;
    assert!(decode_custom_format_list(&zero, options()).is_err());

    // Add one duplicate UUID and one parallel archive so the count check
    // cannot mask the uniqueness check.
    let mut duplicate = source.clone();
    duplicate.extend_from_slice(&source[..6]);
    duplicate.extend_from_slice(&source[6..]);
    assert!(decode_custom_format_list(&duplicate, options()).is_err());
}

#[test]
fn source_rewrite_keeps_unknown_scalar_and_group_spans() {
    let mut source = canonical_number();
    source.extend_from_slice(&[
        0xa0, 0x06, 0x81, 0x00, 0xa3, 0x06, 0xa8, 0x06, 0x01, 0xa4, 0x06,
    ]);
    let write = number_write("#,##0.000", &[]);
    let prepared = prepare_custom_format_rewrite(&source, write, options()).expect("prepare");
    let output = prepared
        .execute(RewriteExecutionLimits::exact(
            prepared.execution_requirements(),
        ))
        .expect("rewrite");
    assert!(
        output
            .bytes()
            .windows(4)
            .any(|window| window == [0xa0, 0x06, 0x81, 0x00])
    );
    assert!(
        output
            .bytes()
            .windows(7)
            .any(|window| window == [0xa3, 0x06, 0xa8, 0x06, 0x01, 0xa4, 0x06])
    );
    assert_eq!(
        decode_custom_format(output.bytes(), options())
            .expect("readback")
            .default_format()
            .pattern(),
        "#,##0.000"
    );
}

#[test]
fn conditions_are_bounded_and_semantically_checked() {
    let format = FormatStructWrite::new(NATIVE_CUSTOM_NUMBER_FORMAT_TYPE, "#,##0");
    let condition = CustomConditionWrite::with_double(1, 5.0, format);
    let source = canonical_custom_format(number_write("#,##0", &[condition]), options())
        .expect("canonical")
        .into_bytes();
    let snapshot = decode_custom_format(&source, options()).expect("decode");
    let condition = snapshot
        .conditions()
        .next()
        .expect("condition")
        .expect("valid");
    assert_eq!(condition.condition_type(), 1);
    assert_eq!(condition.threshold(), 5.0);
    assert!(decode_custom_format(&source, options().with_max_items(0)).is_err());

    // Change only the condition's nested family (270 -> 271).  The
    // archive's optional format type appears after the condition in the
    // canonical spelling, so this exercises the second-pass family check.
    let mut mismatched = source;
    let marker = [0x08, 0x8e, 0x02];
    let mut occurrences = mismatched
        .windows(marker.len())
        .enumerate()
        .filter_map(|(index, window)| (window == marker).then_some(index));
    let _default = occurrences.next().expect("default format type");
    let condition_type = occurrences.next().expect("condition format type");
    mismatched[condition_type + 1] = 0x8f;
    assert!(decode_custom_format(&mismatched, options()).is_err());
}

#[test]
fn malformed_wire_and_cross_family_fields_fail_closed() {
    let valid = canonical_number();
    let mut duplicate = valid.clone();
    duplicate.extend_from_slice(&[0x08, 0xfe, 0x01]);
    assert!(decode_custom_format(&duplicate, options()).is_err());
    let mut wrong = valid;
    // `decimal_places` is a known non-custom field of FormatStructArchive.
    wrong.extend_from_slice(&[0x12, 0x01, 0x00]);
    assert!(decode_custom_format(&wrong, options()).is_err());
    assert!(decode_custom_format(&[0x0a, 0x01, 0xff], options()).is_err());

    let mut unclosed_group = canonical_number();
    unclosed_group.extend_from_slice(&[0xa3, 0x06, 0x08, 0x01]);
    assert!(decode_custom_format(&unclosed_group, options()).is_err());
}

#[test]
fn buffa_repeated_views_are_charged_in_reports() {
    let format = FormatStructWrite::new(NATIVE_CUSTOM_NUMBER_FORMAT_TYPE, "#,##0");
    let condition = CustomConditionWrite::with_double(1, 5.0, format);
    let conditions = [condition];
    let archive = number_write("#,##0", &conditions);
    let source = canonical_custom_format(archive, options())
        .expect("canonical archive")
        .into_bytes();
    let (_, report) = decode_custom_format_with_report(&source, options()).expect("archive");
    assert!(report.allocations() > 0);
    assert!(report.scratch_bytes() > 0);
    assert_eq!(report.retained_bytes(), source.len());

    let uuid = Uuid::new(1, 2);
    let uuids = [uuid];
    let formats = [archive];
    let list_source =
        canonical_custom_format_list(CustomFormatListWrite::new(&uuids, &formats), options())
            .expect("canonical list")
            .into_bytes();
    let (_, list_report) =
        decode_custom_format_list_with_report(&list_source, options()).expect("list");
    // The generated list view owns two repeated byte vectors and the
    // nested archive view owns one repeated condition vector.
    assert!(list_report.allocations() >= 3);
    assert!(list_report.scratch_bytes() >= report.scratch_bytes());
    assert_eq!(list_report.retained_bytes(), list_source.len());
}

#[test]
fn prepared_requirements_enforce_buffa_materialization_limits() {
    let format = FormatStructWrite::new(NATIVE_CUSTOM_NUMBER_FORMAT_TYPE, "#,##0");
    let condition = CustomConditionWrite::with_double(1, 5.0, format);
    let conditions = [condition];
    let write = number_write("#,##0", &conditions);
    let prepared = prepare_custom_format_write(write, options()).expect("prepare");
    let requirements = prepared.execution_requirements();
    assert!(requirements.allocations() > 0);
    assert!(requirements.scratch_bytes() > 0);
    assert!(requirements.retained_bytes() > 0);

    let output = prepared
        .execute(RewriteExecutionLimits::exact(requirements))
        .expect("exact execution");
    assert_eq!(output.report().allocations(), requirements.allocations());
    assert_eq!(
        output.report().scratch_bytes(),
        requirements.scratch_bytes()
    );
    assert_eq!(
        output.report().retained_bytes(),
        requirements.retained_bytes()
    );

    let allocation_limit = requirements.allocations() - 1;
    let error = prepared
        .execute(RewriteExecutionLimits::exact(requirements).with_allocations(allocation_limit))
        .expect_err("allocation limit must fail before emission");
    assert!(matches!(
        error.resource_limit(),
        Some(DecodeLimit::Allocation { .. })
    ));

    let scratch_limit = requirements.scratch_bytes() - 1;
    let error = prepared
        .execute(RewriteExecutionLimits::exact(requirements).with_scratch_bytes(scratch_limit))
        .expect_err("scratch limit must fail before emission");
    assert!(matches!(
        error.resource_limit(),
        Some(DecodeLimit::Scratch { .. })
    ));

    let retained_limit = requirements.retained_bytes() - 1;
    let error = prepared
        .execute(RewriteExecutionLimits::exact(requirements).with_retained_bytes(retained_limit))
        .expect_err("retained limit must fail before emission");
    assert!(matches!(
        error.resource_limit(),
        Some(DecodeLimit::Retained { .. })
    ));
}
