use super::*;

fn options(source: &[u8]) -> DecodeOptions {
    DecodeOptions::for_source(source)
}

fn varint_field(number: u32, value: u64, output: &mut Vec<u8>) {
    let mut tag = u64::from(number) << 3;
    while tag >= 128 {
        output.push((tag as u8 & 0x7f) | 0x80);
        tag >>= 7;
    }
    output.push(tag as u8);
    let mut value = value;
    while value >= 128 {
        output.push((value as u8 & 0x7f) | 0x80);
        value >>= 7;
    }
    output.push(value as u8);
}

fn bytes_field(number: u32, value: &[u8], output: &mut Vec<u8>) {
    let mut tag = u64::from(number) << 3 | 2;
    let mut tag_bytes = [0u8; 10];
    let mut index = 0;
    while tag >= 128 {
        tag_bytes[index] = (tag as u8 & 0x7f) | 0x80;
        tag >>= 7;
        index += 1;
    }
    tag_bytes[index] = tag as u8;
    output.extend_from_slice(&tag_bytes[..=index]);
    let mut length = value.len() as u64;
    while length >= 128 {
        output.push((length as u8 & 0x7f) | 0x80);
        length >>= 7;
    }
    output.push(length as u8);
    output.extend_from_slice(value);
}

fn fixed64_field(number: u32, output: &mut Vec<u8>) {
    let mut tag = u64::from(number) << 3 | 1;
    let mut tag_bytes = [0u8; 10];
    let mut index = 0;
    while tag >= 128 {
        tag_bytes[index] = (tag as u8 & 0x7f) | 0x80;
        tag >>= 7;
        index += 1;
    }
    tag_bytes[index] = tag as u8;
    output.extend_from_slice(&tag_bytes[..=index]);
    output.extend_from_slice(&[0; 8]);
}

fn model() -> Vec<u8> {
    let mut output = Vec::new();
    bytes_field(TABLE_ID_FIELD, b"id", &mut output);
    bytes_field(TABLE_STYLE_FIELD, &[0x0a, 0x01, 0x08, 0x01], &mut output);
    bytes_field(BASE_DATA_STORE_FIELD, &[0x0a, 0x00], &mut output);
    varint_field(TABLE_ROWS_FIELD, 3, &mut output);
    varint_field(TABLE_COLUMNS_FIELD, 4, &mut output);
    bytes_field(TABLE_NAME_FIELD, b"Table", &mut output);
    fixed64_field(DEFAULT_ROW_HEIGHT_FIELD, &mut output);
    fixed64_field(DEFAULT_COLUMN_WIDTH_FIELD, &mut output);
    bytes_field(
        BODY_CELL_STYLE_FIELD,
        &[0x0a, 0x01, 0x08, 0x02],
        &mut output,
    );
    bytes_field(
        HEADER_ROW_STYLE_FIELD,
        &[0x0a, 0x01, 0x08, 0x03],
        &mut output,
    );
    bytes_field(
        HEADER_COLUMN_STYLE_FIELD,
        &[0x0a, 0x01, 0x08, 0x04],
        &mut output,
    );
    bytes_field(
        FOOTER_ROW_STYLE_FIELD,
        &[0x0a, 0x01, 0x08, 0x05],
        &mut output,
    );
    bytes_field(
        BODY_TEXT_STYLE_FIELD,
        &[0x0a, 0x01, 0x08, 0x06],
        &mut output,
    );
    bytes_field(
        HEADER_ROW_TEXT_STYLE_FIELD,
        &[0x0a, 0x01, 0x08, 0x07],
        &mut output,
    );
    bytes_field(
        HEADER_COLUMN_TEXT_STYLE_FIELD,
        &[0x0a, 0x01, 0x08, 0x08],
        &mut output,
    );
    bytes_field(
        FOOTER_ROW_TEXT_STYLE_FIELD,
        &[0x0a, 0x01, 0x08, 0x09],
        &mut output,
    );
    output
}

#[test]
fn projects_required_identity_name_and_dimensions_borrowed_from_source() {
    let source = model();
    let (snapshot, report) = decode_table_model_with_report(&source, options(&source))
        .expect("strict table-model projection");
    assert_eq!(snapshot.table_id(), "id");
    assert_eq!(snapshot.table_name(), "Table");
    assert_eq!((snapshot.rows(), snapshot.columns()), (3, 4));
    assert_eq!(snapshot.number_of_rows(), 3);
    assert_eq!(snapshot.number_of_columns(), 4);
    assert_eq!(report.input_bytes(), source.len());
    assert_eq!(report.fields(), 16);
    assert_eq!(report.work_bytes(), source.len() * 3);
    assert_eq!(report.text_bytes(), 7);
    assert_eq!(report.allocations(), 0);
    assert_eq!(report.retained_bytes(), 0);
    assert_eq!(report.scratch_bytes(), 0);
    let table_name_ptr = snapshot.table_name().as_ptr() as usize;
    let source_start = source.as_ptr() as usize;
    assert!(table_name_ptr >= source_start && table_name_ptr < source_start + source.len());
}

#[test]
fn canonical_unknown_scalars_fixed_values_bytes_and_groups_are_accepted() {
    let mut source = model();
    varint_field(100, 7, &mut source);
    source.extend_from_slice(&[0x99, 0x06]);
    source.extend_from_slice(&[0; 8]);
    source.extend_from_slice(&[0xa2, 0x06, 0x01, 0x7f]);
    source.extend_from_slice(&[0xab, 0x06, 0x08, 0x01, 0xac, 0x06]);
    assert!(decode_table_model(&source, options(&source)).is_ok());
}

#[test]
fn missing_duplicate_wrong_wire_and_noncanonical_known_fields_fail_closed() {
    let source = model();
    let name_start = source
        .windows(2)
        .position(|window| window == [0x42, 0x05])
        .expect("table name field");
    let mut missing = source.clone();
    missing.drain(name_start..name_start + 7);
    assert_eq!(
        decode_table_model(&missing, options(&missing))
            .expect_err("missing name")
            .missing_required_field(),
        Some("TST.TableModelArchive.table_name")
    );

    let mut duplicate = source.clone();
    varint_field(TABLE_ROWS_FIELD, 9, &mut duplicate);
    assert_eq!(
        decode_table_model(&duplicate, options(&duplicate))
            .expect_err("duplicate rows")
            .duplicate_singular_field(),
        Some("TST.TableModelArchive.number_of_rows")
    );

    let mut wrong_wire = source.clone();
    wrong_wire.push(0x32);
    wrong_wire.push(1);
    wrong_wire.push(0);
    assert!(decode_table_model(&wrong_wire, options(&wrong_wire)).is_err());

    let mut noncanonical = source.clone();
    noncanonical.extend_from_slice(&[0xa0, 0x06, 0x81, 0x00]);
    assert_eq!(
        decode_table_model(&noncanonical, options(&noncanonical))
            .expect_err("noncanonical unknown scalar")
            .noncanonical_reason(),
        Some("protobuf varint value")
    );

    let mut optional_wrong_wire = source.clone();
    bytes_field(50, &[], &mut optional_wrong_wire);
    assert!(decode_table_model(&optional_wrong_wire, options(&optional_wrong_wire)).is_err());

    let mut optional_duplicate = source.clone();
    varint_field(9, 1, &mut optional_duplicate);
    varint_field(9, 2, &mut optional_duplicate);
    assert_eq!(
        decode_table_model(&optional_duplicate, options(&optional_duplicate))
            .expect_err("duplicate optional field")
            .duplicate_singular_field(),
        Some("TST.TableModelArchive.number_of_header_rows")
    );

    let mut packed_repeated = source;
    bytes_field(90, &[1], &mut packed_repeated);
    assert!(decode_table_model(&packed_repeated, options(&packed_repeated)).is_err());
}

#[test]
fn limits_are_typed_and_exact_at_the_boundary() {
    let source = model();
    let exact = options(&source);
    assert!(decode_table_model(&source, exact).is_ok());
    assert_eq!(
        decode_table_model(&source, exact.with_max_input_bytes(source.len() - 1),)
            .expect_err("input bytes")
            .resource_limit(),
        Some(DecodeLimit::Bytes {
            observed: source.len(),
            maximum: source.len() - 1,
        })
    );
    assert_eq!(
        decode_table_model(&source, exact.with_max_fields(3))
            .expect_err("fields")
            .resource_limit(),
        Some(DecodeLimit::Fields {
            observed: 4,
            maximum: 3,
        })
    );
    assert_eq!(
        decode_table_model(&source, exact.with_max_work_bytes(source.len() * 3 - 1))
            .expect_err("work")
            .resource_limit(),
        Some(DecodeLimit::Work {
            observed: source.len() * 3,
            maximum: source.len() * 3 - 1,
        })
    );
    assert_eq!(
        decode_table_model(&source, exact.with_max_work_bytes(source.len() - 1))
            .expect_err("strict source-pass work")
            .resource_limit(),
        Some(DecodeLimit::Work {
            observed: source.len(),
            maximum: source.len() - 1,
        })
    );
    assert_eq!(
        decode_table_model(&source, exact.with_max_text_bytes(6))
            .expect_err("text bytes")
            .resource_limit(),
        Some(DecodeLimit::Text {
            observed: 7,
            maximum: 6,
        })
    );
    assert_eq!(
        decode_table_model(&source, exact.with_recursion_limit(0))
            .expect_err("nesting")
            .resource_limit(),
        Some(DecodeLimit::Nesting {
            observed: 0,
            maximum: MAX_RECURSION,
        })
    );
}

#[test]
fn unknown_group_depth_and_malformed_framing_fail_closed() {
    let mut source = model();
    source.extend_from_slice(&[0xab, 0x06, 0xac, 0x06]);
    assert!(decode_table_model(&source, options(&source)).is_ok());

    let mut source = model();
    source.extend_from_slice(&[0xab, 0x06, 0x08, 0x01]);
    assert!(decode_table_model(&source, options(&source)).is_err());

    let mut source = model();
    source.extend_from_slice(&[0xab, 0x06, 0xab, 0x06, 0xac, 0x06, 0xac, 0x06]);
    assert_eq!(
        decode_table_model(&source, options(&source).with_recursion_limit(1))
            .expect_err("deep group")
            .resource_limit(),
        Some(DecodeLimit::Nesting {
            observed: 2,
            maximum: 1,
        })
    );

    for malformed in [
        vec![
            0x08, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0x02,
        ],
        vec![0x0a, 0x80, 0x00],
        vec![0x30],
    ] {
        assert!(decode_table_model(&malformed, options(&malformed)).is_err());
    }
}

fn rewrite_options(source: &[u8]) -> DecodeOptions {
    let bytes = source.len().max(1);
    DecodeOptions::for_source(source)
        .with_max_input_bytes(bytes)
        .with_max_output_bytes(bytes.saturating_mul(2))
        .with_max_fields(bytes.saturating_mul(2))
        .with_max_work_bytes(bytes.saturating_mul(8))
        .with_max_text_bytes(bytes)
        .with_max_allocations(1)
        .with_max_retained_bytes(bytes.saturating_mul(2))
        .with_max_scratch_bytes(bytes.saturating_mul(3))
}

#[test]
fn prepared_name_rewrite_preserves_unknowns_and_inverse_is_exact() {
    let mut source = model();
    varint_field(100, 7, &mut source);
    source.extend_from_slice(&[0xab, 0x06, 0xab, 0x06, 0xac, 0x06, 0xac, 0x06]);
    let options = rewrite_options(&source);
    let prepared = prepare_table_model_name_rewrite(&source, "Renamed", options)
        .expect("prepare table name rewrite");
    let requirements = prepared.execution_requirements();
    assert!(prepared.prepare_report().changed());
    assert!(requirements.output_bytes() > source.len());
    assert!(requirements.allocations() > 0);
    assert!(requirements.retained_bytes() > 0);
    assert!(requirements.scratch_bytes() > 0);
    let output = prepared
        .execute(requirements.exact())
        .expect("execute table name rewrite");
    assert_eq!(output.report(), prepared.prepare_report());
    assert!(
        output
            .bytes()
            .windows(2)
            .any(|window| window == [0xa0, 0x06])
    );
    assert!(
        output
            .bytes()
            .windows(8)
            .any(|window| window == [0xab, 0x06, 0xab, 0x06, 0xac, 0x06, 0xac, 0x06])
    );
    let rewritten = decode_table_model(
        output.bytes(),
        options.with_max_input_bytes(output.bytes().len()),
    )
    .expect("read rewritten table model");
    assert_eq!(rewritten.table_name(), "Renamed");
    assert_eq!((rewritten.rows(), rewritten.columns()), (3, 4));

    let inverse_options = rewrite_options(output.bytes());
    let inverse = rewrite_table_model_name(output.bytes(), "Table", inverse_options)
        .expect("inverse table name rewrite");
    assert_eq!(inverse, source);
}

#[test]
fn unchanged_name_rewrite_is_an_exact_noop() {
    let source = model();
    let options = rewrite_options(&source);
    let prepared = prepare_table_model_name_rewrite(&source, "Table", options)
        .expect("prepare no-op table name rewrite");
    assert!(!prepared.prepare_report().changed());
    let output = prepared
        .execute(prepared.execution_requirements().exact())
        .expect("execute no-op table name rewrite");
    assert_eq!(output.bytes(), source.as_slice());
}

#[test]
fn name_rewrite_rejects_duplicate_wrong_wire_invalid_utf8_and_stale_fingerprint() {
    let source = model();
    let options = rewrite_options(&source);

    let mut duplicate = source.clone();
    bytes_field(TABLE_NAME_FIELD, b"Other", &mut duplicate);
    let duplicate_error =
        prepare_table_model_name_rewrite(&duplicate, "Renamed", rewrite_options(&duplicate))
            .expect_err("duplicate table name");
    assert_eq!(
        duplicate_error.duplicate_singular_field(),
        Some("TST.TableModelArchive.table_name")
    );

    let mut wrong_wire = source.clone();
    varint_field(TABLE_NAME_FIELD, 1, &mut wrong_wire);
    assert!(
        prepare_table_model_name_rewrite(&wrong_wire, "Renamed", rewrite_options(&wrong_wire))
            .is_err()
    );

    let mut invalid_utf8 = source.clone();
    let name = invalid_utf8
        .windows(5)
        .position(|window| window == b"Table")
        .expect("table name payload");
    invalid_utf8[name] = 0xff;
    let utf8_error = decode_table_model(&invalid_utf8, rewrite_options(&invalid_utf8))
        .expect_err("invalid table name UTF-8");
    assert_eq!(
        utf8_error.noncanonical_reason(),
        Some("string is not valid UTF-8")
    );

    let stale = TableModelNameWrite::new("Renamed").with_fingerprint(0);
    assert!(
        prepare_table_model_name_rewrite(&source, stale, options)
            .expect_err("stale table-model fingerprint")
            .to_string()
            .contains("fingerprint")
    );
}

#[test]
fn name_rewrite_execution_rejects_each_maximum_at_minus_one() {
    let mut source = model();
    source.extend_from_slice(&[0xab, 0x06, 0xab, 0x06, 0xac, 0x06, 0xac, 0x06]);
    let options = rewrite_options(&source);
    let prepared = prepare_table_model_name_rewrite(&source, "Renamed", options)
        .expect("prepare bounded table name rewrite");
    let requirements = prepared.execution_requirements();

    let assert_limit = |limits: TableModelNameRewriteLimits, expected: DecodeLimit| {
        assert_eq!(
            prepared
                .execute(limits)
                .expect_err("minus-one rewrite limit")
                .resource_limit(),
            Some(expected)
        );
    };

    let maximum = requirements.input_bytes().saturating_sub(1);
    assert_limit(
        requirements.exact().with_input_bytes(maximum),
        DecodeLimit::Bytes {
            observed: requirements.input_bytes(),
            maximum,
        },
    );

    let maximum = requirements.output_bytes().saturating_sub(1);
    assert_limit(
        requirements.exact().with_output_bytes(maximum),
        DecodeLimit::Output {
            observed: requirements.output_bytes(),
            maximum,
        },
    );

    let maximum = requirements.fields().saturating_sub(1);
    assert_limit(
        requirements.exact().with_fields(maximum),
        DecodeLimit::Fields {
            observed: requirements.fields(),
            maximum,
        },
    );

    let maximum = requirements.work_bytes().saturating_sub(1);
    assert_limit(
        requirements.exact().with_work_bytes(maximum),
        DecodeLimit::Work {
            observed: requirements.work_bytes(),
            maximum,
        },
    );

    let maximum = requirements.text_bytes().saturating_sub(1);
    assert_limit(
        requirements.exact().with_text_bytes(maximum),
        DecodeLimit::Text {
            observed: requirements.text_bytes(),
            maximum,
        },
    );

    let maximum = requirements.max_depth().saturating_sub(1);
    assert_limit(
        requirements.exact().with_max_depth(maximum),
        DecodeLimit::Nesting {
            observed: requirements.max_depth(),
            maximum,
        },
    );

    let maximum = requirements.allocations().saturating_sub(1);
    assert_limit(
        requirements.exact().with_allocations(maximum),
        DecodeLimit::Allocations {
            observed: requirements.allocations(),
            maximum,
        },
    );

    let maximum = requirements.retained_bytes().saturating_sub(1);
    assert_limit(
        requirements.exact().with_retained_bytes(maximum),
        DecodeLimit::Retained {
            observed: requirements.retained_bytes(),
            maximum,
        },
    );

    let maximum = requirements.scratch_bytes().saturating_sub(1);
    assert_limit(
        requirements.exact().with_scratch_bytes(maximum),
        DecodeLimit::Scratch {
            observed: requirements.scratch_bytes(),
            maximum,
        },
    );
}
