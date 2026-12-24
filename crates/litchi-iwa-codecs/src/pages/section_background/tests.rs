use super::*;

fn encode_varint_field(number: u32, value: u64) -> Vec<u8> {
    let mut output = Vec::new();
    append_varint_field(&mut output, number, value);
    output
}

fn encode_fixed32_field(number: u32, bits: u32) -> Vec<u8> {
    let mut output = Vec::new();
    append_fixed32_field(&mut output, number, bits);
    output
}

fn encode_bytes_field(number: u32, payload: &[u8]) -> Vec<u8> {
    let mut output = Vec::new();
    append_bytes_field(&mut output, number, payload);
    output
}

fn solid_fill(red: f32, green: f32, blue: f32, alpha: f32, space: RgbSpace) -> Vec<u8> {
    let mut budget = Budget::new(0, options()).unwrap();
    encode_solid_fill(red, green, blue, alpha, space, &mut budget).unwrap()
}

fn options() -> DecodeOptions {
    DecodeOptions::new(1 << 20, 1 << 20, 1 << 16, 1 << 24, 16)
}

fn solid(space: RgbSpace) -> BackgroundWrite {
    BackgroundWrite::Solid {
        red: 0.25,
        green: 0.5,
        blue: 0.75,
        alpha: 1.0,
        rgb_space: space,
    }
}

fn section_with_fill(fill: &[u8]) -> Vec<u8> {
    let mut source = encode_varint_field(17, 1);
    source.extend_from_slice(&encode_bytes_field(SECTION_BACKGROUND_FIELD, fill));
    source.extend_from_slice(&encode_varint_field(31, 7));
    source
}

#[test]
fn absent_create_decode_clear_and_exact_noop() {
    let source = encode_varint_field(17, 1);
    let (none, _) = decode_section_background_with_report(&source, options()).unwrap();
    assert_eq!(none, BackgroundSnapshot::None);

    let (created, report) =
        rewrite_section_background_with_report(&source, solid(RgbSpace::Srgb), options()).unwrap();
    assert!(report.changed);
    let (snapshot, _) = decode_section_background_with_report(&created, options()).unwrap();
    assert_eq!(snapshot, solid(RgbSpace::Srgb).snapshot());

    let (noop, report) =
        rewrite_section_background_with_report(&created, solid(RgbSpace::Srgb), options()).unwrap();
    assert!(!report.changed);
    assert_eq!(noop, created);

    let (cleared, _) =
        rewrite_section_background_with_report(&created, BackgroundWrite::Clear, options())
            .unwrap();
    assert_eq!(cleared, source);
}

#[test]
fn p3_roundtrips_exact_float_bits() {
    let source = Vec::new();
    let (candidate, _) =
        rewrite_section_background_with_report(&source, solid(RgbSpace::DisplayP3), options())
            .unwrap();
    let (snapshot, _) = decode_section_background_with_report(&candidate, options()).unwrap();
    assert_eq!(snapshot, solid(RgbSpace::DisplayP3).snapshot());
}

#[test]
fn solid_patch_preserves_unknown_fill_color_and_section_spans() {
    let mut color = encode_varint_field(COLOR_MODEL_FIELD, RGB_MODEL);
    color.extend_from_slice(&encode_fixed32_field(COLOR_RED_FIELD, 0.1f32.to_bits()));
    color.extend_from_slice(&encode_varint_field(99, 123));
    color.extend_from_slice(&encode_fixed32_field(COLOR_GREEN_FIELD, 0.5f32.to_bits()));
    color.extend_from_slice(&encode_fixed32_field(COLOR_BLUE_FIELD, 0.75f32.to_bits()));
    let color_unknown = encode_varint_field(99, 123);
    let mut fill = encode_varint_field(100, 456);
    fill.extend_from_slice(&encode_bytes_field(FILL_COLOR_FIELD, &color));
    let fill_unknown = encode_varint_field(100, 456);
    let source = section_with_fill(&fill);
    let section_unknown = encode_varint_field(31, 7);

    let (candidate, _) =
        rewrite_section_background_with_report(&source, solid(RgbSpace::Srgb), options()).unwrap();
    assert!(
        candidate
            .windows(color_unknown.len())
            .any(|span| span == color_unknown)
    );
    assert!(
        candidate
            .windows(fill_unknown.len())
            .any(|span| span == fill_unknown)
    );
    assert!(
        candidate
            .windows(section_unknown.len())
            .any(|span| span == section_unknown)
    );
    let (snapshot, _) = decode_section_background_with_report(&candidate, options()).unwrap();
    assert_eq!(snapshot, solid(RgbSpace::Srgb).snapshot());
}

#[test]
fn valid_gradient_is_unsupported_but_malformed_nested_wire_is_rejected() {
    let gradient = encode_varint_field(1, 0);
    let fill = encode_bytes_field(FILL_GRADIENT_FIELD, &gradient);
    let source = section_with_fill(&fill);
    let (snapshot, _) = decode_section_background_with_report(&source, options()).unwrap();
    assert_eq!(snapshot, BackgroundSnapshot::Unsupported);
    assert!(
        rewrite_section_background_with_report(&source, BackgroundWrite::Clear, options(),)
            .is_err()
    );
    assert!(
        rewrite_section_background_with_report(&source, solid(RgbSpace::Srgb), options(),).is_err()
    );

    let malformed_gradient = [0x12, 0x02, 0x08];
    let fill = encode_bytes_field(FILL_GRADIENT_FIELD, &malformed_gradient);
    assert!(decode_section_background_with_report(&section_with_fill(&fill), options()).is_err());
}

#[test]
fn strict_selected_shape_and_channel_validation_fail_closed() {
    let fill = solid_fill(0.1, 0.2, 0.3, 1.0, RgbSpace::Srgb);
    let mut duplicate = section_with_fill(&fill);
    duplicate.extend_from_slice(&encode_bytes_field(SECTION_BACKGROUND_FIELD, &fill));
    assert!(decode_section_background_with_report(&duplicate, options()).is_err());

    let wrong_wire = encode_varint_field(SECTION_BACKGROUND_FIELD, 1);
    assert!(decode_section_background_with_report(&wrong_wire, options()).is_err());

    let nan = solid_fill(f32::NAN, 0.2, 0.3, 1.0, RgbSpace::Srgb);
    assert!(decode_section_background_with_report(&section_with_fill(&nan), options()).is_err());
    assert!(
        rewrite_section_background_with_report(
            &[],
            BackgroundWrite::Solid {
                red: 1.1,
                green: 0.0,
                blue: 0.0,
                alpha: 1.0,
                rgb_space: RgbSpace::Srgb,
            },
            options(),
        )
        .is_err()
    );
}

#[test]
fn unsupported_nested_known_fields_remain_schema_strict() {
    let fill = encode_bytes_field(FILL_GRADIENT_FIELD, &encode_varint_field(4, 2));
    assert!(decode_section_background_with_report(&section_with_fill(&fill), options()).is_err());

    let fill = encode_bytes_field(FILL_IMAGE_FIELD, &encode_varint_field(8, 2));
    assert!(decode_section_background_with_report(&section_with_fill(&fill), options()).is_err());

    let fill = encode_bytes_field(FILL_IMAGE_FIELD, &encode_bytes_field(1, &[]));
    assert!(decode_section_background_with_report(&section_with_fill(&fill), options()).is_err());

    let malformed_color = encode_varint_field(COLOR_MODEL_FIELD, RGB_MODEL);
    let mut mixed = encode_bytes_field(FILL_COLOR_FIELD, &malformed_color);
    mixed.extend_from_slice(&encode_bytes_field(
        FILL_GRADIENT_FIELD,
        &encode_varint_field(1, 0),
    ));
    assert!(decode_section_background_with_report(&section_with_fill(&mixed), options()).is_err());

    let mut duplicate_cmyk = encode_varint_field(COLOR_MODEL_FIELD, 2);
    duplicate_cmyk.extend_from_slice(&encode_fixed32_field(COLOR_CYAN_FIELD, 0.1f32.to_bits()));
    duplicate_cmyk.extend_from_slice(&encode_fixed32_field(COLOR_CYAN_FIELD, 0.2f32.to_bits()));
    let fill = encode_bytes_field(FILL_COLOR_FIELD, &duplicate_cmyk);
    assert!(decode_section_background_with_report(&section_with_fill(&fill), options()).is_err());
}

#[test]
fn output_and_work_limits_refuse_before_candidate_escape() {
    let source = encode_varint_field(17, 1);
    let (candidate, _) =
        rewrite_section_background_with_report(&source, solid(RgbSpace::Srgb), options()).unwrap();
    let exact = DecodeOptions::new(1 << 20, candidate.len(), 1 << 16, 1 << 24, 16);
    assert!(rewrite_section_background_with_report(&source, solid(RgbSpace::Srgb), exact).is_ok());
    let short = DecodeOptions::new(1 << 20, candidate.len() - 1, 1 << 16, 1 << 24, 16);
    assert!(matches!(
        rewrite_section_background_with_report(&source, solid(RgbSpace::Srgb), short)
            .unwrap_err()
            .limit(),
        Some(LimitKind::OutputBytes { .. })
    ));

    let (_, report) = decode_section_background_with_report(&candidate, options()).unwrap();
    let short_work = DecodeOptions::new(1 << 20, 1 << 20, 1 << 16, report.work_bytes - 1, 16);
    assert!(matches!(
        decode_section_background_with_report(&candidate, short_work)
            .unwrap_err()
            .limit(),
        Some(LimitKind::WorkBytes { .. })
    ));
}

#[test]
fn candidate_readback_uses_output_ceiling_independently_of_input() {
    let source = encode_varint_field(17, 1);
    let (candidate, _) =
        rewrite_section_background_with_report(&source, solid(RgbSpace::Srgb), options()).unwrap();
    let limits = DecodeOptions::new(source.len(), candidate.len(), 1 << 16, 1 << 24, 16);
    let (rewritten, report) =
        rewrite_section_background_with_report(&source, solid(RgbSpace::Srgb), limits)
            .expect("candidate may exceed the source input ceiling");
    assert_eq!(rewritten, candidate);
    assert!(report.changed);
}

#[test]
fn source_projection_never_uses_prost_or_generated_encoding() {
    let source = concat!(
        include_str!("../section_background.rs"),
        include_str!("read.rs"),
        include_str!("rewrite.rs"),
        include_str!("wire.rs"),
    );
    assert!(!source.contains("prost::"));
    assert!(!source.contains("to_owned_message"));
    assert!(!source.contains("encode_to_vec"));
    assert!(!source.contains("try_encode"));
    assert!(!source.contains(".encode("));
}
