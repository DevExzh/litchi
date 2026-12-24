use super::*;

fn push_varint(mut value: u64, output: &mut Vec<u8>) {
    while value >= 128 {
        output.push((value as u8 & 127) | 128);
        value >>= 7;
    }
    output.push(value as u8);
}

fn varint_field(number: u32, value: u64) -> Vec<u8> {
    let mut output = Vec::new();
    push_varint(u64::from(number) << 3, &mut output);
    push_varint(value, &mut output);
    output
}

fn dimensions() -> Vec<u8> {
    let mut output = varint_field(TABLE_ROWS_FIELD, 1);
    output.extend(varint_field(TABLE_COLUMNS_FIELD, 1));
    output
}

#[test]
fn preserves_header_presence_and_rejects_strict_failures() -> Result<(), DecodeError> {
    let source = [
        0x30, 10, 0x38, 5, 0x48, 2, 0x50, 3, 0x58, 1, 0x60, 1, 0x68, 0, 0xe8, 1, 1, 0x80, 2, 0,
    ];
    let snapshot = decode_table_header_settings(
        &source,
        DecodeOptions::new(source.len(), 9, source.len() * 2, 2),
    )?;
    assert_eq!(snapshot.rows(), 10);
    assert_eq!(snapshot.columns(), 5);
    assert_eq!(snapshot.header_rows(), Some(2));
    assert_eq!(snapshot.header_columns(), Some(3));
    assert_eq!(snapshot.footer_rows(), Some(1));
    assert_eq!(snapshot.header_rows_frozen(), Some(true));
    assert_eq!(snapshot.header_columns_frozen(), Some(false));
    assert_eq!(snapshot.repeating_header_rows_enabled(), Some(true));
    assert_eq!(snapshot.repeating_header_columns_enabled(), Some(false));
    let duplicate = [0x30, 1, 0x30, 2, 0x38, 1];
    assert_eq!(
        decode_table_header_settings(
            &duplicate,
            DecodeOptions::new(duplicate.len(), 3, duplicate.len() * 2, 2)
        )
        .expect_err("duplicate")
        .duplicate_singular_field(),
        Some("TST.TableModelArchive.number_of_rows")
    );
    let bad_bool = [0x30, 1, 0x38, 1, 0x60, 2];
    assert_eq!(
        decode_table_header_settings(
            &bad_bool,
            DecodeOptions::new(bad_bool.len(), 3, bad_bool.len() * 2, 2)
        )
        .expect_err("bool")
        .noncanonical_reason(),
        Some("bool scalar is not zero or one")
    );
    Ok(())
}

#[test]
fn unknown_groups_are_bounded_and_canonical() -> Result<(), DecodeError> {
    let one_group = [0x30, 1, 0x38, 1, 0xa3, 0x06, 0x08, 1, 0xa4, 0x06];
    assert!(
        decode_table_header_settings(
            &one_group,
            DecodeOptions::new(one_group.len(), 5, one_group.len() * 2, 1)
        )
        .is_ok()
    );
    assert_eq!(
        decode_table_header_settings(
            &one_group,
            DecodeOptions::new(one_group.len(), 4, one_group.len() * 2, 1)
        )
        .expect_err("fields")
        .field_limit_values(),
        Some((5, 4))
    );
    let dimensions = [0x30, 1, 0x38, 1];
    assert_eq!(
        decode_table_header_settings(&dimensions, DecodeOptions::new(4, 2, 7, 1))
            .expect_err("work")
            .work_limit_values(),
        Some((8, 7))
    );
    let nested_groups = [
        0x30, 1, 0x38, 1, 0xa3, 0x06, 0xab, 0x06, 0xac, 0x06, 0xa4, 0x06,
    ];
    assert_eq!(
        decode_table_header_settings(
            &nested_groups,
            DecodeOptions::new(nested_groups.len(), 5, nested_groups.len() * 2, 1)
        )
        .expect_err("depth")
        .wire_resource_limit(),
        Some(WireResourceLimit::Nesting {
            observed: 2,
            maximum: 1
        })
    );
    let mismatched = [0x30, 1, 0x38, 1, 0xa3, 0x06, 0xac, 0x06];
    assert!(
        decode_table_header_settings(
            &mismatched,
            DecodeOptions::new(mismatched.len(), 4, mismatched.len() * 2, 2)
        )
        .is_err()
    );
    let noncanonical_length = [0x30, 1, 0x38, 1, 0x82, 0x06, 0x80, 0, 0];
    assert_eq!(
        decode_table_header_settings(
            &noncanonical_length,
            DecodeOptions::new(
                noncanonical_length.len(),
                3,
                noncanonical_length.len() * 2,
                2
            )
        )
        .expect_err("length")
        .noncanonical_reason(),
        Some("length-delimited size")
    );
    Ok(())
}

#[test]
fn table_driven_strict_wire_regressions() {
    let dims = dimensions();
    for (source, required) in [
        (
            varint_field(TABLE_ROWS_FIELD, 1),
            "TST.TableModelArchive.number_of_columns",
        ),
        (
            varint_field(TABLE_COLUMNS_FIELD, 1),
            "TST.TableModelArchive.number_of_rows",
        ),
    ] {
        assert_eq!(
            decode_table_header_settings(
                &source,
                DecodeOptions::new(source.len(), 9, source.len() * 2, 2)
            )
            .expect_err("missing dimension")
            .missing_required_field(),
            Some(required)
        );
    }
    for (field, name) in [
        (TABLE_ROWS_FIELD, "TST.TableModelArchive.number_of_rows"),
        (
            TABLE_COLUMNS_FIELD,
            "TST.TableModelArchive.number_of_columns",
        ),
        (
            HEADER_ROWS_FIELD,
            "TST.TableModelArchive.number_of_header_rows",
        ),
        (
            HEADER_COLUMNS_FIELD,
            "TST.TableModelArchive.number_of_header_columns",
        ),
        (
            FOOTER_ROWS_FIELD,
            "TST.TableModelArchive.number_of_footer_rows",
        ),
        (
            HEADER_ROWS_FROZEN_FIELD,
            "TST.TableModelArchive.header_rows_frozen",
        ),
        (
            HEADER_COLUMNS_FROZEN_FIELD,
            "TST.TableModelArchive.header_columns_frozen",
        ),
        (
            REPEATING_HEADER_ROWS_FIELD,
            "TST.TableModelArchive.repeating_header_rows_enabled",
        ),
        (
            REPEATING_HEADER_COLUMNS_FIELD,
            "TST.TableModelArchive.repeating_header_columns_enabled",
        ),
    ] {
        let mut source = dims.clone();
        source.extend(varint_field(field, 0));
        source.extend(varint_field(field, 0));
        assert_eq!(
            decode_table_header_settings(
                &source,
                DecodeOptions::new(source.len(), 16, source.len() * 2, 2)
            )
            .expect_err("duplicate")
            .duplicate_singular_field(),
            Some(name)
        );
    }
    for field in [TABLE_ROWS_FIELD, HEADER_ROWS_FIELD] {
        let mut source = dims.clone();
        push_varint((u64::from(field) << 3) | 5, &mut source);
        source.extend([0; 4]);
        assert!(
            decode_table_header_settings(
                &source,
                DecodeOptions::new(source.len(), 8, source.len() * 2, 2)
            )
            .is_err()
        );
    }
    for field in [HEADER_ROWS_FROZEN_FIELD, REPEATING_HEADER_COLUMNS_FIELD] {
        let mut source = dims.clone();
        push_varint((u64::from(field) << 3) | 2, &mut source);
        source.push(0);
        assert!(
            decode_table_header_settings(
                &source,
                DecodeOptions::new(source.len(), 8, source.len() * 2, 2)
            )
            .is_err()
        );
    }
    let mut overflow = dims.clone();
    overflow.extend(varint_field(HEADER_ROWS_FIELD, u64::from(u32::MAX) + 1));
    assert_eq!(
        decode_table_header_settings(
            &overflow,
            DecodeOptions::new(overflow.len(), 8, overflow.len() * 2, 2)
        )
        .expect_err("overflow")
        .noncanonical_reason(),
        Some("uint32 scalar exceeds u32")
    );
    let mut bool_two = dims.clone();
    bool_two.extend(varint_field(HEADER_ROWS_FROZEN_FIELD, 2));
    assert_eq!(
        decode_table_header_settings(
            &bool_two,
            DecodeOptions::new(bool_two.len(), 8, bool_two.len() * 2, 2)
        )
        .expect_err("bool")
        .noncanonical_reason(),
        Some("bool scalar is not zero or one")
    );
    for source in [
        vec![0xb0, 0, 1, 0x38, 1],
        vec![0x30, 0x81, 0, 0x38, 1],
        vec![0x30],
    ] {
        assert!(
            decode_table_header_settings(
                &source,
                DecodeOptions::new(source.len(), 8, source.len() * 2, 2)
            )
            .is_err()
        );
    }
}

#[test]
fn preserves_all_unknown_wire_forms() -> Result<(), DecodeError> {
    let mut source = dimensions();
    source.extend(varint_field(100, 1));
    push_varint((101_u64 << 3) | 1, &mut source);
    source.extend([0; 8]);
    push_varint((102_u64 << 3) | 2, &mut source);
    source.extend([2, 9, 8]);
    push_varint((103_u64 << 3) | 3, &mut source);
    source.extend([8, 1]);
    push_varint((103_u64 << 3) | 4, &mut source);
    push_varint((104_u64 << 3) | 5, &mut source);
    source.extend([0; 4]);
    assert!(
        decode_table_header_settings(
            &source,
            DecodeOptions::new(source.len(), 9, source.len() * 2, 2)
        )
        .is_ok()
    );
    let unclosed = [0x30, 1, 0x38, 1, 0xa3, 0x06];
    assert!(
        decode_table_header_settings(
            &unclosed,
            DecodeOptions::new(unclosed.len(), 3, unclosed.len() * 2, 2)
        )
        .is_err()
    );
    let noncanonical_length = [0x30, 1, 0x38, 1, 0xb2, 0x06, 0x80, 0, 0];
    assert_eq!(
        decode_table_header_settings(
            &noncanonical_length,
            DecodeOptions::new(
                noncanonical_length.len(),
                3,
                noncanonical_length.len() * 2,
                2
            )
        )
        .expect_err("length")
        .noncanonical_reason(),
        Some("length-delimited size")
    );
    Ok(())
}

#[test]
fn rewrite_changes_optional_presence_and_retains_unknown_source_spans() -> Result<(), DecodeError> {
    let mut source = dimensions();
    source.extend(varint_field(100, 7));
    source.extend(varint_field(HEADER_ROWS_FIELD, 2));
    source.extend(varint_field(FOOTER_ROWS_FIELD, 1));
    source.extend([0xe8, 1, 1]);
    let write = TableHeaderSettingsWrite::new(
        Some(3),
        None,
        Some(2),
        Some(false),
        None,
        Some(true),
        Some(false),
    );
    let options = DecodeOptions::for_source(&source).with_max_output_bytes(source.len() + 64);
    let (rewritten, report) = rewrite_table_header_settings_with_report(&source, write, options)?;
    assert!(report.changed());
    assert_eq!(report.allocations(), 1);
    assert!(rewritten.windows(2).any(|window| window == [0xa0, 6]));
    assert!(rewritten.windows(2).any(|window| window == [0xe8, 1]));
    assert!(rewritten.windows(2).any(|window| window == [0xa0, 6]));
    assert!(!rewritten.windows(2).any(|window| window == [0x50, 2]));
    assert_eq!(
        decode_table_header_settings(&rewritten, DecodeOptions::for_source(&rewritten))?,
        TableHeaderSettingsSnapshot {
            rows: 1,
            columns: 1,
            header_rows: Some(3),
            header_columns: None,
            footer_rows: Some(2),
            header_rows_frozen: Some(false),
            header_columns_frozen: None,
            repeating_header_rows_enabled: Some(true),
            repeating_header_columns_enabled: Some(false),
        }
    );
    Ok(())
}

#[test]
fn rewrite_appends_absent_selected_fields_and_is_exactly_bounded() -> Result<(), DecodeError> {
    let source = dimensions();
    let write =
        TableHeaderSettingsWrite::new(Some(1), Some(2), None, None, Some(true), None, Some(false));
    let options = DecodeOptions::for_source(&source).with_max_output_bytes(source.len() + 32);
    let (rewritten, report) = rewrite_table_header_settings_with_report(&source, write, options)?;
    assert_eq!(report.output_bytes(), rewritten.len());
    assert_eq!(report.allocations(), 1);
    let exact = options.with_max_output_bytes(rewritten.len());
    assert!(rewrite_table_header_settings_with_report(&source, write, exact).is_ok());
    assert!(
        rewrite_table_header_settings_with_report(
            &source,
            write,
            options.with_max_output_bytes(rewritten.len() - 1)
        )
        .is_err()
    );
    Ok(())
}

#[test]
fn rewrite_noop_copies_source_and_selected_wire_remains_strict() -> Result<(), DecodeError> {
    let mut source = dimensions();
    source.extend(varint_field(HEADER_ROWS_FIELD, 2));
    let write = TableHeaderSettingsWrite::new(Some(2), None, None, None, None, None, None);
    let options = DecodeOptions::for_source(&source);
    let (rewritten, report) = rewrite_table_header_settings_with_report(&source, write, options)?;
    assert_eq!(rewritten, source);
    assert!(!report.changed());
    assert_eq!(report.output_bytes(), source.len());

    let mut malformed = dimensions();
    malformed.extend([0x50, 0x81, 0]);
    let error = rewrite_table_header_settings_with_report(
        &malformed,
        write,
        DecodeOptions::for_source(&malformed),
    )
    .expect_err("selected overlong values must fail before a write");
    assert_eq!(error.noncanonical_reason(), Some("protobuf varint value"));
    Ok(())
}

#[test]
fn rewrite_required_dimensions_remain_canonical_and_wire_strict() {
    let write = TableHeaderSettingsWrite::default();
    let required_key = [0xb0, 0x80, 0x00, 1, 0x38, 1];
    assert_eq!(
        rewrite_table_header_settings_with_report(
            &required_key,
            write,
            DecodeOptions::for_source(&required_key),
        )
        .expect_err("required key")
        .noncanonical_reason(),
        Some("protobuf field key")
    );

    let required_value = [0x30, 0x81, 0x00, 0x38, 1];
    assert_eq!(
        rewrite_table_header_settings_with_report(
            &required_value,
            write,
            DecodeOptions::for_source(&required_value),
        )
        .expect_err("required value")
        .noncanonical_reason(),
        Some("protobuf varint value")
    );

    let required_wrong_wire = [0x32, 1, 1, 0x38, 1];
    assert!(
        rewrite_table_header_settings_with_report(
            &required_wrong_wire,
            write,
            DecodeOptions::for_source(&required_wrong_wire),
        )
        .is_err()
    );
}

#[test]
fn rewrite_retains_noncanonical_unknown_framing_byte_for_byte() -> Result<(), DecodeError> {
    let mut source = dimensions();
    let unknown_varint = [0xa0, 0x06, 0x81, 0x00];
    let unknown_length = [0xb2, 0x06, 0x80, 0x00];
    source.extend(unknown_varint);
    source.extend(unknown_length);
    let write = TableHeaderSettingsWrite::new(Some(2), None, None, None, None, None, None);
    let options = DecodeOptions::for_source(&source).with_max_output_bytes(source.len() + 16);
    let (rewritten, report) = rewrite_table_header_settings_with_report(&source, write, options)?;
    assert!(report.changed());
    assert!(
        rewritten
            .windows(unknown_varint.len())
            .any(|window| window == unknown_varint)
    );
    assert!(
        rewritten
            .windows(unknown_length.len())
            .any(|window| window == unknown_length)
    );
    assert!(decode_table_header_settings(&source, options).is_err());
    Ok(())
}

#[test]
fn rewrite_output_reservation_is_fallible_and_typed() {
    let error = reserve_output(usize::MAX).expect_err("oversized reservation");
    assert_eq!(error.allocation_amount(), Some(usize::MAX));
}

#[test]
fn rewrite_report_replays_at_exact_limits_before_allocation() -> Result<(), DecodeError> {
    let mut source = dimensions();
    source.extend([0xa0, 0x06, 0x81, 0x00, 0xa3, 0x06, 0x08, 1, 0xa4, 0x06]);
    let write = TableHeaderSettingsWrite::new(Some(3), None, None, None, Some(true), None, None);
    let broad = DecodeOptions::for_source(&source).with_max_output_bytes(source.len() + 32);
    let (expected, report) = rewrite_table_header_settings_with_report(&source, write, broad)?;
    let exact = DecodeOptions::new(
        source.len(),
        report.fields(),
        report.work_bytes(),
        report.max_depth().max(1),
    )
    .with_max_output_bytes(report.output_bytes());
    let before = output_allocations();
    let (actual, exact_report) = rewrite_table_header_settings_with_report(&source, write, exact)?;
    assert_eq!(actual, expected);
    assert_eq!(exact_report.output_bytes(), report.output_bytes());
    assert_eq!(output_allocations(), before + 1);

    let before = output_allocations();
    let below_fields = DecodeOptions::new(
        source.len(),
        report.fields().saturating_sub(1),
        report.work_bytes(),
        report.max_depth().max(1),
    )
    .with_max_output_bytes(report.output_bytes());
    assert!(rewrite_table_header_settings_with_report(&source, write, below_fields).is_err());
    assert_eq!(output_allocations(), before);

    let before = output_allocations();
    let below_work = DecodeOptions::new(
        source.len(),
        report.fields(),
        report.work_bytes().saturating_sub(1),
        report.max_depth().max(1),
    )
    .with_max_output_bytes(report.output_bytes());
    assert!(rewrite_table_header_settings_with_report(&source, write, below_work).is_err());
    assert_eq!(output_allocations(), before);
    Ok(())
}

#[test]
fn prepared_rewrite_replays_exact_limits_and_unknown_framing() -> Result<(), DecodeError> {
    let mut source = dimensions();
    let unknown_varint = [0xa0, 0x06, 0x07];
    let unknown_group = [0xa3, 0x06, 0x08, 1, 0xa4, 0x06];
    source.extend(unknown_varint);
    source.extend(unknown_group);
    let write =
        TableHeaderSettingsWrite::new(Some(3), None, None, Some(true), None, None, Some(false));
    let options = DecodeOptions::for_source(&source).with_max_output_bytes(source.len() + 32);
    let prepared = prepare_table_header_settings_rewrite(&source, write, options)?;
    let requirements = prepared.execution_requirements();
    let preparation = prepared.prepare_report();
    assert_eq!(preparation.output_bytes(), requirements.output_bytes);
    assert_eq!(preparation.fields(), requirements.fields);
    assert_eq!(preparation.work_bytes(), requirements.work_bytes);
    assert_eq!(preparation.max_depth(), requirements.max_depth);
    assert_eq!(preparation.allocations(), requirements.allocations);
    assert_eq!(preparation.retained_bytes(), requirements.retained_bytes);
    assert_eq!(preparation.scratch_bytes(), requirements.scratch_bytes);

    let output = prepared.execute(requirements.exact())?;
    assert_eq!(output.report(), preparation);
    assert!(
        output
            .bytes()
            .windows(unknown_varint.len())
            .any(|window| { window == unknown_varint })
    );
    assert!(
        output
            .bytes()
            .windows(unknown_group.len())
            .any(|window| { window == unknown_group })
    );
    let snapshot =
        decode_table_header_settings(output.bytes(), DecodeOptions::for_source(output.bytes()))?;
    assert_eq!(snapshot.optional_write(), write);
    Ok(())
}

#[test]
fn prepared_noop_is_byte_exact_and_allocates_only_on_execute() -> Result<(), DecodeError> {
    let mut source = dimensions();
    source.extend(varint_field(HEADER_ROWS_FIELD, 2));
    source.extend([0xa0, 0x06, 0x81, 0x00]);
    let write = TableHeaderSettingsWrite::new(Some(2), None, None, None, None, None, None);
    let prepared =
        prepare_table_header_settings_rewrite(&source, write, DecodeOptions::for_source(&source))?;
    let requirements = prepared.execution_requirements();
    let preparation = prepared.prepare_report();
    assert!(!preparation.changed());
    assert_eq!(requirements.output_bytes, source.len());
    assert_eq!(requirements.allocations, 1);
    assert_eq!(requirements.scratch_bytes, source.len());
    let before = output_allocations();
    let output = prepared.execute(requirements.exact())?;
    assert_eq!(output.bytes(), source.as_slice());
    assert_eq!(output.report(), preparation);
    assert_eq!(output_allocations(), before + 1);
    Ok(())
}

#[test]
fn prepared_limits_reject_before_candidate_allocation() -> Result<(), DecodeError> {
    let source = dimensions();
    let write = TableHeaderSettingsWrite::new(
        Some(3),
        Some(2),
        Some(1),
        Some(true),
        Some(false),
        Some(true),
        Some(false),
    );
    let options = DecodeOptions::for_source(&source).with_max_output_bytes(source.len() + 64);
    let baseline =
        prepare_table_header_settings_rewrite(&source, write, options)?.execution_requirements();

    let cases = vec![
        RewriteExecutionLimits::exact(baseline).with_fields(baseline.fields.saturating_sub(1)),
        RewriteExecutionLimits::exact(baseline)
            .with_work_bytes(baseline.work_bytes.saturating_sub(1)),
        RewriteExecutionLimits::exact(baseline)
            .with_max_depth(baseline.max_depth.saturating_sub(1)),
        RewriteExecutionLimits::exact(baseline)
            .with_output_bytes(baseline.output_bytes.saturating_sub(1)),
        RewriteExecutionLimits::exact(baseline)
            .with_allocations(baseline.allocations.saturating_sub(1)),
        RewriteExecutionLimits::exact(baseline)
            .with_retained_bytes(baseline.retained_bytes.saturating_sub(1)),
        RewriteExecutionLimits::exact(baseline)
            .with_scratch_bytes(baseline.scratch_bytes.saturating_sub(1)),
    ];

    for limits in cases {
        let prepared = prepare_table_header_settings_rewrite(&source, write, options)?;
        let before = output_allocations();
        assert!(prepared.execute(limits).is_err());
        assert_eq!(output_allocations(), before);
    }
    Ok(())
}
