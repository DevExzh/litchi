use super::*;

fn native_number_format(decimal_places: u32, negative_style: u32, show: bool) -> Vec<u8> {
    let mut source = Vec::new();
    emit_varint_field(
        &mut source,
        NUMBER_FORMAT_TYPE_FIELD,
        u64::from(NATIVE_NUMBER_FORMAT_TYPE),
    )
    .expect("type");
    emit_varint_field(
        &mut source,
        NUMBER_FORMAT_DECIMAL_PLACES_FIELD,
        u64::from(decimal_places),
    )
    .expect("decimal places");
    emit_varint_field(
        &mut source,
        NUMBER_FORMAT_NEGATIVE_STYLE_FIELD,
        u64::from(negative_style),
    )
    .expect("negative style");
    emit_varint_field(
        &mut source,
        NUMBER_FORMAT_SHOW_THOUSANDS_SEPARATOR_FIELD,
        u64::from(show),
    )
    .expect("thousands separator");
    source
}

#[test]
fn number_format_native_fixture_uses_borrowed_buffa_parity_view() {
    let source = [
        0x08, 0x80, 0x02, // format_type = 256
        0x10, 0xfd, 0x01, // decimal_places = automatic (253)
        0x20, 0x02, // negative_style = red
        0x28, 0x01, // show_thousands_separator = true
    ];
    let (snapshot, report) =
        decode_number_format_with_report(&source, options()).expect("number format");
    assert_eq!(snapshot.raw(), source.as_slice());
    assert_eq!(snapshot.format_type(), NATIVE_NUMBER_FORMAT_TYPE);
    assert_eq!(snapshot.decimal_places(), NATIVE_AUTOMATIC_DECIMAL_PLACES);
    assert_eq!(snapshot.negative_style(), 2);
    assert!(snapshot.show_thousands_separator());
    assert_eq!(report.input_bytes(), source.len());
    assert_eq!(report.fields(), 4);
    assert_eq!(report.work_bytes(), source.len() * 2);
    assert_eq!(report.allocations(), 0);
}

#[test]
fn number_format_accepts_native_scalar_domains_only() {
    for decimal_places in [
        0,
        MAX_NUMBER_DECIMAL_PLACES,
        NATIVE_AUTOMATIC_DECIMAL_PLACES,
    ] {
        let source = native_number_format(decimal_places, 0, false);
        assert!(decode_number_format(&source, options()).is_ok());
    }
    for negative_style in 0..=3 {
        let source = native_number_format(2, negative_style, false);
        assert!(decode_number_format(&source, options()).is_ok());
    }
    for show in [false, true] {
        let source = native_number_format(2, 0, show);
        assert!(decode_number_format(&source, options()).is_ok());
    }
    for decimal_places in [31, 254] {
        let source = native_number_format(decimal_places, 0, false);
        assert!(decode_number_format(&source, options()).is_err());
    }
    let source = native_number_format(2, 4, false);
    assert!(decode_number_format(&source, options()).is_err());
    let source = native_number_format(2, 0, false);
    let mut invalid_bool = source;
    *invalid_bool.last_mut().expect("bool byte") = 2;
    assert!(decode_number_format(&invalid_bool, options()).is_err());
}

#[test]
fn number_format_rejects_missing_duplicate_wrong_and_incompatible_fields() {
    let fields = [
        &[0x08, 0x80, 0x02][..],
        &[0x10, 0x02][..],
        &[0x20, 0x00][..],
        &[0x28, 0x00][..],
    ];
    for omitted in 0..fields.len() {
        let mut source = Vec::new();
        for (index, field) in fields.iter().enumerate() {
            if index != omitted {
                source.extend_from_slice(field);
            }
        }
        assert!(decode_number_format(&source, options()).is_err());
    }

    let mut duplicate = native_number_format(2, 0, false);
    duplicate.extend_from_slice(&[0x08, 0x80, 0x02]);
    assert!(decode_number_format(&duplicate, options()).is_err());

    let wrong_wire = [
        0x0a, 0x01, 0x00, // field 1 encoded as length-delimited
        0x10, 0x02, 0x20, 0x00, 0x28, 0x00,
    ];
    assert!(decode_number_format(&wrong_wire, options()).is_err());

    let mut noncanonical = native_number_format(2, 0, false);
    noncanonical.splice(1..3, [0x80, 0x82, 0x00]);
    assert!(decode_number_format(&noncanonical, options()).is_err());

    for incompatible in [[0x1a, 0x00], [0x30, 0x01], [0x72, 0x00]] {
        let mut source = native_number_format(2, 0, false);
        source.extend_from_slice(&incompatible);
        assert!(decode_number_format(&source, options()).is_err());
    }
}

#[test]
fn number_format_rejects_malformed_groups_but_preserves_unknown_extensions() {
    let mut unterminated = native_number_format(2, 0, false);
    unterminated.extend_from_slice(&[0xa3, 0x06, 0x08, 0x01]);
    assert!(decode_number_format(&unterminated, options()).is_err());

    let mut unmatched_end = native_number_format(2, 0, false);
    unmatched_end.extend_from_slice(&[0xa4, 0x06]);
    assert!(decode_number_format(&unmatched_end, options()).is_err());

    let unknown_group = [0xa3, 0x06, 0xa8, 0x06, 0x01, 0xa4, 0x06];
    let mut source = native_number_format(2, 0, false);
    source.extend_from_slice(&[0xa0, 0x06, 0x81, 0x00]); // overlong unknown scalar 1
    source.extend_from_slice(&unknown_group);
    let (snapshot, report) =
        decode_number_format_with_report(&source, options()).expect("unknown extension");
    assert_eq!(snapshot.raw(), source.as_slice());
    assert_eq!(report.work_bytes(), source.len() * 2);

    let write = NumberFormatWrite::new(30, 3, true);
    let output = rewrite_number_format(&source, write, options()).expect("rewrite");
    assert!(output.bytes().ends_with(&[
        0xa0, 0x06, 0x81, 0x00, 0xa3, 0x06, 0xa8, 0x06, 0x01, 0xa4, 0x06,
    ]));
    let rewritten = decode_number_format(output.bytes(), options()).expect("rewritten");
    assert_eq!(NumberFormatWrite::from_snapshot(rewritten), write);

    let no_op = rewrite_number_format(
        output.bytes(),
        NumberFormatWrite::from_snapshot(rewritten),
        options(),
    )
    .expect("no-op rewrite");
    assert_eq!(no_op.bytes(), output.bytes());
}

#[test]
fn number_format_rewrite_rejects_varint_growth_within_original_message_ceiling() {
    // `decimal_places = 0` uses a one-byte varint. Automatic decimal
    // places (`253`) uses two bytes, so the source-preserving candidate is
    // one byte larger. Keep a large opaque extension in the source so the
    // caller's message ceiling is above the small-format threshold; this
    // exercises candidate preflight rather than the source scan.
    let mut source = native_number_format(0, 0, false);
    source.extend_from_slice(&[0xa2, 0x06, 0x80, 0x02]); // unknown field 100, 256 bytes
    source.resize(source.len() + 256, 0xde);
    let mut bounded = options();
    bounded.max_message_bytes = source.len();

    assert!(decode_number_format(&source, bounded).is_ok());
    let error = prepare_number_format_rewrite(
        &source,
        NumberFormatWrite::new(NATIVE_AUTOMATIC_DECIMAL_PLACES, 0, false),
        bounded,
    )
    .expect_err("encoded growth must stay within the caller ceiling");
    assert!(matches!(
        error.resource_limit(),
        Some(DecodeLimit::InputBytes { observed, maximum })
            if observed == source.len() + 1 && maximum == source.len()
    ));
}

#[test]
fn prepared_number_format_execution_is_finite_and_measured() {
    let source = native_number_format(2, 0, false);
    let write = NumberFormatWrite::new(30, 3, true);
    let prepared = prepare_number_format_rewrite(&source, write, options()).expect("prepare");
    let requirements = prepared.execution_requirements();
    assert!(requirements.output_bytes() > 0);
    assert!(requirements.fields() >= 8);
    assert!(requirements.work_bytes() >= requirements.output_bytes());
    assert_eq!(requirements.allocations(), 1);
    assert_eq!(
        prepared
            .execute(RewriteExecutionLimits::exact(requirements))
            .expect("exact execution")
            .bytes()
            .len(),
        requirements.output_bytes()
    );

    assert!(matches!(
        prepared
            .execute(
                RewriteExecutionLimits::exact(requirements)
                    .with_output_bytes(requirements.output_bytes() - 1),
            )
            .expect_err("output minus one")
            .resource_limit(),
        Some(DecodeLimit::OutputBytes { .. })
    ));
    assert!(matches!(
        prepared
            .execute(
                RewriteExecutionLimits::exact(requirements).with_fields(requirements.fields() - 1),
            )
            .expect_err("fields minus one")
            .resource_limit(),
        Some(DecodeLimit::Fields { .. })
    ));
    assert!(matches!(
        prepared
            .execute(
                RewriteExecutionLimits::exact(requirements)
                    .with_work_bytes(requirements.work_bytes() - 1),
            )
            .expect_err("work minus one")
            .resource_limit(),
        Some(DecodeLimit::Work { .. })
    ));
    assert!(matches!(
        prepared
            .execute(RewriteExecutionLimits::exact(requirements).with_allocations(0))
            .expect_err("allocation refused")
            .resource_limit(),
        Some(DecodeLimit::Allocation { .. })
    ));
    assert!(matches!(
        prepared
            .execute(
                RewriteExecutionLimits::exact(requirements)
                    .with_retained_bytes(requirements.retained_bytes() - 1),
            )
            .expect_err("retained minus one")
            .resource_limit(),
        Some(DecodeLimit::Retained { .. })
    ));
}

#[test]
fn canonical_number_format_append_roundtrips_through_lazy_projection() {
    let write = NumberFormatWrite::new(NATIVE_AUTOMATIC_DECIMAL_PLACES, 1, true);
    let prepared = prepare_number_format_write(write, options()).expect("prepare append");
    let requirements = prepared.execution_requirements();
    let output = prepared
        .execute(RewriteExecutionLimits::exact(requirements))
        .expect("append");
    let snapshot = decode_number_format(output.bytes(), options()).expect("read append");
    assert_eq!(NumberFormatWrite::from_snapshot(snapshot), write);
    assert_eq!(
        output.bytes(),
        &[0x08, 0x80, 0x02, 0x10, 0xfd, 0x01, 0x20, 0x01, 0x28, 0x01]
    );
    assert_eq!(
        canonical_number_format(write, options())
            .expect("one-shot")
            .bytes(),
        output.bytes()
    );
}

#[test]
fn number_format_rejects_limits_above_the_buffa_hard_ceiling() {
    let source = native_number_format(2, 0, false);
    let mut invalid = options();
    invalid.max_message_bytes = usize::MAX;
    assert!(matches!(
        decode_number_format(&source, invalid)
            .expect_err("oversized Buffa configuration")
            .resource_limit(),
        Some(DecodeLimit::InputBytes { observed, maximum })
            if observed == usize::MAX
                && maximum == usize::try_from(buffa::MAX_MESSAGE_BYTES)
                    .expect("Buffa ceiling fits usize")
    ));
}

fn native_percentage_format(decimal_places: u32, negative_style: u32, show: bool) -> Vec<u8> {
    let mut source = Vec::new();
    emit_varint_field(
        &mut source,
        NUMBER_FORMAT_TYPE_FIELD,
        u64::from(NATIVE_PERCENTAGE_FORMAT_TYPE),
    )
    .expect("type");
    emit_varint_field(
        &mut source,
        NUMBER_FORMAT_DECIMAL_PLACES_FIELD,
        u64::from(decimal_places),
    )
    .expect("decimal places");
    emit_varint_field(
        &mut source,
        NUMBER_FORMAT_NEGATIVE_STYLE_FIELD,
        u64::from(negative_style),
    )
    .expect("negative style");
    emit_varint_field(
        &mut source,
        NUMBER_FORMAT_SHOW_THOUSANDS_SEPARATOR_FIELD,
        u64::from(show),
    )
    .expect("thousands separator");
    source
}

fn native_currency_format(
    decimal_places: u32,
    currency_code: &str,
    negative_style: u32,
    show: bool,
    accounting: bool,
) -> Vec<u8> {
    let mut source = Vec::new();
    emit_varint_field(
        &mut source,
        FORMAT_TYPE_FIELD,
        u64::from(NATIVE_CURRENCY_FORMAT_TYPE),
    )
    .expect("type");
    emit_varint_field(
        &mut source,
        FORMAT_DECIMAL_PLACES_FIELD,
        u64::from(decimal_places),
    )
    .expect("decimal places");
    emit_len_field(
        &mut source,
        FORMAT_CURRENCY_CODE_FIELD,
        currency_code.as_bytes(),
    )
    .expect("currency code");
    emit_varint_field(
        &mut source,
        FORMAT_NEGATIVE_STYLE_FIELD,
        u64::from(negative_style),
    )
    .expect("negative style");
    emit_varint_field(
        &mut source,
        FORMAT_SHOW_THOUSANDS_SEPARATOR_FIELD,
        u64::from(show),
    )
    .expect("thousands separator");
    emit_varint_field(
        &mut source,
        FORMAT_USE_ACCOUNTING_STYLE_FIELD,
        u64::from(accounting),
    )
    .expect("accounting style");
    source
}

#[test]
fn currency_format_native_fixture_is_strict_and_buffa_lazy() {
    let source = native_currency_format(NATIVE_AUTOMATIC_DECIMAL_PLACES, "EUR", 3, true, true);
    let (snapshot, report) = currency_codec::decode_currency_format_with_report(&source, options())
        .expect("currency format");
    assert_eq!(snapshot.raw(), source.as_slice());
    assert_eq!(snapshot.format_type(), NATIVE_CURRENCY_FORMAT_TYPE);
    assert_eq!(
        snapshot.decimal_places(),
        Some(NATIVE_AUTOMATIC_DECIMAL_PLACES)
    );
    assert_eq!(snapshot.currency_code(), Some("EUR"));
    assert_eq!(snapshot.negative_style(), Some(3));
    assert_eq!(snapshot.show_thousands_separator(), Some(true));
    assert_eq!(snapshot.use_accounting_style(), Some(true));
    assert_eq!(report.input_bytes(), source.len());
    assert_eq!(report.fields(), 6);
    assert_eq!(report.work_bytes(), source.len() * 2);
    assert_eq!(report.text_bytes(), 3);
    assert_eq!(report.allocations(), 0);
}

#[test]
fn currency_format_accepts_only_native_domains_and_complete_fields() {
    for decimal_places in [
        0,
        MAX_NUMBER_DECIMAL_PLACES,
        NATIVE_AUTOMATIC_DECIMAL_PLACES,
    ] {
        let source = native_currency_format(decimal_places, "USD", 0, false, false);
        assert!(currency_codec::decode_currency_format(&source, options()).is_ok());
    }
    for negative_style in 0..=3 {
        let source = native_currency_format(2, "USD", negative_style, false, false);
        assert!(currency_codec::decode_currency_format(&source, options()).is_ok());
    }
    for show in [false, true] {
        let source = native_currency_format(2, "USD", 0, show, false);
        assert!(currency_codec::decode_currency_format(&source, options()).is_ok());
    }
    for accounting in [false, true] {
        let source = native_currency_format(2, "USD", 0, false, accounting);
        assert!(currency_codec::decode_currency_format(&source, options()).is_ok());
    }
    for decimal_places in [31, 254] {
        let source = native_currency_format(decimal_places, "USD", 0, false, false);
        assert!(currency_codec::decode_currency_format(&source, options()).is_err());
    }
    let source = native_currency_format(2, "USD", 4, false, false);
    assert!(currency_codec::decode_currency_format(&source, options()).is_err());
    for code in ["usd", "US", "EURO", "€UR"] {
        let source = native_currency_format(2, code, 0, false, false);
        assert!(currency_codec::decode_currency_format(&source, options()).is_err());
    }

    let complete = native_currency_format(2, "USD", 0, false, false);
    let fields = [
        &[0x08, 0x81, 0x02][..],
        &[0x10, 0x02][..],
        &[0x1a, 0x03, b'U', b'S', b'D'][..],
        &[0x20, 0x00][..],
        &[0x28, 0x00][..],
        &[0x30, 0x00][..],
    ];
    for omitted in 0..fields.len() {
        let mut source = Vec::new();
        for (index, field) in fields.iter().enumerate() {
            if index != omitted {
                source.extend_from_slice(field);
            }
        }
        assert!(currency_codec::decode_currency_format(&source, options()).is_err());
    }
    let mut invalid_bool = complete.clone();
    let last = invalid_bool.len() - 1;
    *invalid_bool.get_mut(last).expect("bool byte") = 2;
    assert!(currency_codec::decode_currency_format(&invalid_bool, options()).is_err());

    let mut incompatible = complete;
    incompatible.extend_from_slice(&[0x38, 0x01]);
    assert!(currency_codec::decode_currency_format(&incompatible, options()).is_err());
}

#[test]
fn currency_format_rewrite_preserves_unknown_source_and_prepared_accounting() {
    let mut source = native_currency_format(2, "USD", 0, false, false);
    let unknown = [
        0xa0, 0x06, 0x81, 0x00, // unknown scalar 100, overlong value spelling
        0xa3, 0x06, 0xa8, 0x06, 0x01, 0xa4, 0x06, // unknown balanced group
    ];
    source.extend_from_slice(&unknown);
    let write = currency_codec::CurrencyFormatWrite::new("JPY", 30, 3, true, true);
    let prepared = currency_codec::prepare_currency_format_rewrite(&source, write, options())
        .expect("prepare currency rewrite");
    let requirements = prepared.execution_requirements();
    let output = prepared
        .execute(RewriteExecutionLimits::exact(requirements))
        .expect("execute currency rewrite");
    assert_eq!(output.bytes().len(), requirements.output_bytes());
    assert_eq!(output.report().fields(), requirements.fields());
    assert_eq!(output.report().work_bytes(), requirements.work_bytes());
    assert!(output.bytes().ends_with(&unknown));
    let snapshot = currency_codec::decode_currency_format(output.bytes(), options())
        .expect("rewritten currency");
    assert_eq!(
        currency_codec::CurrencyFormatWrite::from_snapshot(snapshot),
        write
    );

    let no_op = currency_codec::rewrite_currency_format(
        output.bytes(),
        currency_codec::CurrencyFormatWrite::from_snapshot(snapshot),
        options(),
    )
    .expect("currency no-op rewrite");
    assert_eq!(no_op.bytes(), output.bytes());
    assert!(matches!(
        prepared
            .execute(
                RewriteExecutionLimits::exact(requirements)
                    .with_output_bytes(requirements.output_bytes() - 1)
            )
            .expect_err("output ceiling")
            .resource_limit(),
        Some(DecodeLimit::OutputBytes { .. })
    ));
    assert!(matches!(
        prepared
            .execute(
                RewriteExecutionLimits::exact(requirements)
                    .with_work_bytes(requirements.work_bytes() - 1)
            )
            .expect_err("work ceiling")
            .resource_limit(),
        Some(DecodeLimit::Work { .. })
    ));
}

#[test]
fn currency_format_canonical_append_has_exact_wire_and_report() {
    let write = currency_codec::CurrencyFormatWrite::new("EUR", 2, 3, true, true);
    let prepared = currency_codec::prepare_currency_format_write(write, options())
        .expect("prepare currency append");
    let requirements = prepared.execution_requirements();
    let output = prepared
        .execute(RewriteExecutionLimits::exact(requirements))
        .expect("currency append");
    assert_eq!(
        output.bytes(),
        &[
            0x08, 0x81, 0x02, // format_type = 257
            0x10, 0x02, // decimal_places = 2
            0x1a, 0x03, b'E', b'U', b'R', // currency_code
            0x20, 0x03, // negative_style = red parentheses
            0x28, 0x01, // show_thousands_separator = true
            0x30, 0x01, // use_accounting_style = true
        ]
    );
    assert_eq!(requirements.fields(), 6);
    assert_eq!(requirements.work_bytes(), output.bytes().len() * 3);
    let (_, report) = currency_codec::decode_currency_format_with_report(output.bytes(), options())
        .expect("decode currency append");
    assert_eq!(report.work_bytes(), output.bytes().len() * 2);
    assert_eq!(report.fields(), requirements.fields());
    assert_eq!(report.text_bytes(), requirements.text_bytes());
    assert_eq!(
        currency_codec::canonical_currency_format(write, options())
            .expect("one-shot currency")
            .bytes(),
        output.bytes()
    );
}

#[test]
fn percentage_format_is_type_258_and_isolated_from_number() {
    let source = [
        0x08, 0x82, 0x02, // format_type = 258
        0x10, 0xfd, 0x01, // decimal_places = automatic (253)
        0x20, 0x03, // negative_style = red parentheses
        0x28, 0x01, // show_thousands_separator = true
    ];
    let (snapshot, report) =
        percentage_codec::decode_percentage_format_with_report(&source, options())
            .expect("percentage format");
    assert_eq!(snapshot.raw(), source.as_slice());
    assert_eq!(snapshot.format_type(), NATIVE_PERCENTAGE_FORMAT_TYPE);
    assert_eq!(snapshot.decimal_places(), NATIVE_AUTOMATIC_DECIMAL_PLACES);
    assert_eq!(snapshot.negative_style(), 3);
    assert!(snapshot.show_thousands_separator());
    assert_eq!(report.input_bytes(), source.len());
    assert_eq!(report.fields(), 4);
    assert_eq!(report.work_bytes(), source.len() * 2);
    assert_eq!(report.allocations(), 0);
    assert!(decode_number_format(&source, options()).is_err());

    let number = native_number_format(2, 0, false);
    assert!(percentage_codec::decode_percentage_format(&number, options()).is_err());
}

#[test]
fn percentage_format_accepts_native_domains_only() {
    for decimal_places in [
        0,
        percentage_codec::MAX_PERCENTAGE_DECIMAL_PLACES,
        NATIVE_AUTOMATIC_DECIMAL_PLACES,
    ] {
        let source = native_percentage_format(decimal_places, 0, false);
        assert!(percentage_codec::decode_percentage_format(&source, options()).is_ok());
    }
    for negative_style in 0..=3 {
        let source = native_percentage_format(2, negative_style, false);
        assert!(percentage_codec::decode_percentage_format(&source, options()).is_ok());
    }
    for show in [false, true] {
        let source = native_percentage_format(2, 0, show);
        assert!(percentage_codec::decode_percentage_format(&source, options()).is_ok());
    }
    for decimal_places in [31, 254] {
        let source = native_percentage_format(decimal_places, 0, false);
        assert!(percentage_codec::decode_percentage_format(&source, options()).is_err());
    }
    let source = native_percentage_format(2, 4, false);
    assert!(percentage_codec::decode_percentage_format(&source, options()).is_err());
    let source = native_percentage_format(2, 0, false);
    let mut invalid_bool = source;
    *invalid_bool.last_mut().expect("bool byte") = 2;
    assert!(percentage_codec::decode_percentage_format(&invalid_bool, options()).is_err());
}

#[test]
fn percentage_format_rejects_malformed_and_known_fields_but_preserves_unknowns() {
    let fields = [
        &[0x08, 0x82, 0x02][..],
        &[0x10, 0x02][..],
        &[0x20, 0x00][..],
        &[0x28, 0x00][..],
    ];
    for omitted in 0..fields.len() {
        let mut source = Vec::new();
        for (index, field) in fields.iter().enumerate() {
            if index != omitted {
                source.extend_from_slice(field);
            }
        }
        assert!(percentage_codec::decode_percentage_format(&source, options()).is_err());
    }

    let mut duplicate = native_percentage_format(2, 0, false);
    duplicate.extend_from_slice(&[0x08, 0x82, 0x02]);
    assert!(percentage_codec::decode_percentage_format(&duplicate, options()).is_err());

    let wrong_wire = [
        0x0a, 0x01, 0x00, // field 1 encoded as length-delimited
        0x10, 0x02, 0x20, 0x00, 0x28, 0x00,
    ];
    assert!(percentage_codec::decode_percentage_format(&wrong_wire, options()).is_err());

    for incompatible in [[0x1a, 0x00], [0x30, 0x01], [0x72, 0x00]] {
        let mut source = native_percentage_format(2, 0, false);
        source.extend_from_slice(&incompatible);
        assert!(percentage_codec::decode_percentage_format(&source, options()).is_err());
    }

    let mut unterminated = native_percentage_format(2, 0, false);
    unterminated.extend_from_slice(&[0xa3, 0x06, 0x08, 0x01]);
    assert!(percentage_codec::decode_percentage_format(&unterminated, options()).is_err());

    let unknown_group = [0xa3, 0x06, 0xa8, 0x06, 0x01, 0xa4, 0x06];
    let mut source = native_percentage_format(2, 0, false);
    source.extend_from_slice(&[0xa0, 0x06, 0x81, 0x00]);
    source.extend_from_slice(&unknown_group);
    let snapshot =
        percentage_codec::decode_percentage_format(&source, options()).expect("unknown extension");
    assert_eq!(snapshot.raw(), source.as_slice());

    let write = percentage_codec::PercentageFormatWrite::new(30, 3, true);
    let output = percentage_codec::rewrite_percentage_format(&source, write, options())
        .expect("percentage rewrite");
    assert!(output.bytes().ends_with(&[
        0xa0, 0x06, 0x81, 0x00, 0xa3, 0x06, 0xa8, 0x06, 0x01, 0xa4, 0x06,
    ]));
    let rewritten = percentage_codec::decode_percentage_format(output.bytes(), options())
        .expect("rewritten percentage");
    assert_eq!(
        percentage_codec::PercentageFormatWrite::from_snapshot(rewritten),
        write
    );
    assert!(
        rewrite_number_format(
            source.as_slice(),
            NumberFormatWrite::new(3, 0, false),
            options()
        )
        .is_err()
    );
}

#[test]
fn prepared_percentage_format_limits_and_canonical_bytes_are_exact() {
    let write =
        percentage_codec::PercentageFormatWrite::new(NATIVE_AUTOMATIC_DECIMAL_PLACES, 1, true);
    let prepared = percentage_codec::prepare_percentage_format_write(write, options())
        .expect("prepare percentage append");
    let requirements = prepared.execution_requirements();
    let output = prepared
        .execute(RewriteExecutionLimits::exact(requirements))
        .expect("percentage append");
    assert_eq!(
        output.bytes(),
        &[0x08, 0x82, 0x02, 0x10, 0xfd, 0x01, 0x20, 0x01, 0x28, 0x01]
    );
    let snapshot = percentage_codec::decode_percentage_format(output.bytes(), options())
        .expect("read percentage append");
    assert_eq!(
        percentage_codec::PercentageFormatWrite::from_snapshot(snapshot),
        write
    );
    assert_eq!(requirements.output_bytes(), output.bytes().len());
    assert_eq!(requirements.fields(), 4);
    assert_eq!(requirements.work_bytes(), output.bytes().len() * 3);
    assert_eq!(requirements.allocations(), 1);
    assert!(matches!(
        percentage_codec::prepare_percentage_format_write(write, options())
            .expect("prepare percentage limits")
            .execute(
                RewriteExecutionLimits::exact(requirements)
                    .with_output_bytes(requirements.output_bytes() - 1),
            )
            .expect_err("percentage output ceiling")
            .resource_limit(),
        Some(DecodeLimit::OutputBytes { .. })
    ));
}
