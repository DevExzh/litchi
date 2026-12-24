use super::*;

fn native_duration_format(
    style: u32,
    largest_unit: u32,
    smallest_unit: u32,
    automatic_units: bool,
) -> Vec<u8> {
    let mut source = Vec::new();
    for (number, value) in [
        (FORMAT_TYPE_FIELD, u64::from(NATIVE_DURATION_FORMAT_TYPE)),
        (FORMAT_DURATION_STYLE_FIELD, u64::from(style)),
        (FORMAT_DURATION_UNIT_LARGEST_FIELD, u64::from(largest_unit)),
        (
            FORMAT_DURATION_UNIT_SMALLEST_FIELD,
            u64::from(smallest_unit),
        ),
        (
            FORMAT_USE_AUTOMATIC_DURATION_UNITS_FIELD,
            u64::from(automatic_units),
        ),
    ] {
        emit_varint_field(&mut source, number, value).expect("duration field");
    }
    source
}

#[test]
fn duration_canonical_prepare_validates_hard_buffa_options() {
    let write = DurationFormatWrite::new(
        NATIVE_DURATION_STYLE_COLON,
        NATIVE_DURATION_UNIT_WEEKS,
        NATIVE_DURATION_UNIT_SECONDS,
        false,
    );
    let oversized_message = DecodeOptions::new(
        usize::MAX,
        16 * 1024,
        16 * 1024,
        64 * 1024,
        64,
        16,
        64,
        4096,
    );
    assert!(matches!(
        prepare_duration_format_write(write, oversized_message)
            .expect_err("oversized message ceiling must fail during prepare")
            .resource_limit(),
        Some(DecodeLimit::InputBytes { observed, .. }) if observed == usize::MAX
    ));

    for recursion_limit in [0, 65] {
        let invalid_recursion = DecodeOptions::new(
            16 * 1024,
            16 * 1024,
            16 * 1024,
            64 * 1024,
            recursion_limit,
            16,
            64,
            4096,
        );
        assert!(matches!(
            prepare_duration_format_write(write, invalid_recursion)
                .expect_err("recursion ceiling must fail during prepare")
                .resource_limit(),
            Some(DecodeLimit::Nesting { .. })
        ));
    }
}

#[test]
fn duration_style_domain_is_explicit_for_decode_and_write() {
    for style in [
        NATIVE_DURATION_STYLE_COLON,
        NATIVE_DURATION_STYLE_ABBREVIATED,
        NATIVE_DURATION_STYLE_FULL_NAMES,
    ] {
        let source = native_duration_format(
            style,
            NATIVE_DURATION_UNIT_WEEKS,
            NATIVE_DURATION_UNIT_SECONDS,
            false,
        );
        assert!(decode_duration_format(&source, options()).is_ok());
        assert!(
            prepare_duration_format_write(
                DurationFormatWrite::new(
                    style,
                    NATIVE_DURATION_UNIT_WEEKS,
                    NATIVE_DURATION_UNIT_SECONDS,
                    false,
                ),
                options(),
            )
            .is_ok()
        );
    }
    for style in [3, u32::MAX] {
        let source = native_duration_format(
            style,
            NATIVE_DURATION_UNIT_WEEKS,
            NATIVE_DURATION_UNIT_SECONDS,
            false,
        );
        assert!(decode_duration_format(&source, options()).is_err());
        assert!(
            prepare_duration_format_write(
                DurationFormatWrite::new(
                    style,
                    NATIVE_DURATION_UNIT_WEEKS,
                    NATIVE_DURATION_UNIT_SECONDS,
                    false,
                ),
                options(),
            )
            .is_err()
        );
    }
}

#[test]
fn duration_debug_redacts_source_bytes_from_core_views() {
    let sentinel = [241_u8, 199, 233, 211, 157, 179, 251];
    let mut source = native_duration_format(
        NATIVE_DURATION_STYLE_ABBREVIATED,
        NATIVE_DURATION_UNIT_HOURS,
        NATIVE_DURATION_UNIT_SECONDS,
        true,
    );
    emit_len_field(&mut source, 46, &sentinel).expect("sentinel field");
    let snapshot = decode_duration_format(&source, options()).expect("duration");
    let snapshot_debug = format!("{snapshot:?}");
    assert!(snapshot_debug.contains("source_bytes"));
    assert!(!snapshot_debug.contains("241, 199, 233, 211, 157, 179, 251"));

    let prepared = prepare_duration_format_rewrite(
        &source,
        DurationFormatWrite::new(
            NATIVE_DURATION_STYLE_FULL_NAMES,
            NATIVE_DURATION_UNIT_MINUTES,
            NATIVE_DURATION_UNIT_SECONDS,
            false,
        ),
        options(),
    )
    .expect("prepare rewrite");
    let prepared_debug = format!("{prepared:?}");
    assert!(prepared_debug.contains("source_bytes"));
    assert!(prepared_debug.contains("requirements"));
    assert!(!prepared_debug.contains("241, 199, 233, 211, 157, 179, 251"));
}
