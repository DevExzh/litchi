use super::*;

fn source() -> Vec<u8> {
    vec![
        0x72, 0x0c, // ImageArchive.imageAdjustments
        0x0d, 0x00, 0x00, 0x00, 0x00, // exposure = 0
        0x15, 0x00, 0x00, 0x00, 0x00, // saturation = 0
        0x68, 0x00, // enhance = false
    ]
}

#[test]
fn decodes_and_preserves_advanced_and_outer_unknowns() {
    let mut bytes = source();
    bytes[1] = 0x11; // the inserted advanced field adds five nested bytes
    bytes.splice(2..2, [0x1d, 0xcd, 0xcc, 0xcc, 0x3e]); // contrast
    bytes.extend_from_slice(&[0x98, 0x06, 0x80, 0x01]);
    let snapshot = decode_image_adjustments(&bytes, DecodeOptions::for_source(&bytes)).unwrap();
    assert_eq!(snapshot.exposure(), Some(0.0));
    assert_eq!(snapshot.saturation(), Some(0.0));
    assert_eq!(snapshot.enhance(), Some(false));
    let write = ImageAdjustmentsWrite::from_values(Some(0.25), Some(-0.5), Some(true));
    let changed = rewrite_image_adjustments(
        &bytes,
        write,
        DecodeOptions::for_source(&bytes).with_max_output_bytes(1024),
    )
    .unwrap();
    assert!(
        changed
            .windows(5)
            .any(|window| window == [0x1d, 0xcd, 0xcc, 0xcc, 0x3e])
    );
    assert!(changed.ends_with(&[0x98, 0x06, 0x80, 0x01]));
    let restored = rewrite_image_adjustments(
        &changed,
        ImageAdjustmentsWrite::from_values(Some(0.0), Some(0.0), Some(false)),
        DecodeOptions::for_source(&changed).with_max_output_bytes(1024),
    )
    .unwrap();
    assert_eq!(restored, bytes);
}

#[test]
fn exact_noop_keeps_empty_and_unknown_payloads() {
    let bytes = vec![0x72, 0x03, 0x98, 0x06, 0x01];
    let output = rewrite_image_adjustments(
        &bytes,
        ImageAdjustmentsWrite::new(),
        DecodeOptions::for_source(&bytes),
    )
    .unwrap();
    assert_eq!(output, bytes);
}

#[test]
fn rejects_duplicate_wrong_wire_nonfinite_and_noncanonical_bool() {
    let duplicate = [0x72, 0x0a, 0x0d, 0, 0, 0, 0, 0x0d, 0, 0, 0, 0];
    assert!(decode_image_adjustments(&duplicate, DecodeOptions::for_source(&duplicate)).is_err());
    let wrong_wire = [0x72, 0x02, 0x08, 0x01];
    assert!(decode_image_adjustments(&wrong_wire, DecodeOptions::for_source(&wrong_wire)).is_err());
    let nonfinite = [0x72, 0x05, 0x0d, 0, 0, 0xc0, 0x7f];
    assert!(decode_image_adjustments(&nonfinite, DecodeOptions::for_source(&nonfinite)).is_err());
    let noncanonical_bool = [0x72, 0x03, 0x68, 0x80, 0x00];
    assert!(
        decode_image_adjustments(
            &noncanonical_bool,
            DecodeOptions::for_source(&noncanonical_bool)
        )
        .is_err()
    );
}

#[test]
fn prepared_limits_are_replayed_before_emission() {
    let bytes = source();
    let prepared = prepare_image_adjustments_rewrite(
        &bytes,
        ImageAdjustmentsWrite::from_values(Some(0.25), Some(-0.5), Some(true)),
        DecodeOptions::for_source(&bytes).with_max_output_bytes(1024),
    )
    .unwrap();
    let requirements = prepared.execution_requirements();
    assert!(
        prepared
            .execute(
                requirements
                    .exact()
                    .with_output_bytes(requirements.output_bytes - 1)
            )
            .unwrap_err()
            .limit_kind()
            .is_some()
    );
    let output = prepared.execute(requirements.exact()).unwrap();
    assert_eq!(output.report().output_bytes(), requirements.output_bytes);
    assert_eq!(output.report().fields(), requirements.fields);
}
