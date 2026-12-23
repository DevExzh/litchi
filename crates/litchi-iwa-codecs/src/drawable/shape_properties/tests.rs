use super::*;

fn options(source: &[u8]) -> DecodeOptions {
    DecodeOptions::for_source(source)
        .with_max_output_bytes(4096)
        .with_resource_limits(1024, 16 * 1024)
        .with_max_allocations(1024)
        .with_max_retained_bytes(source.len().saturating_add(8192))
        .with_max_scratch_bytes(64 * 1024)
}

fn push_noncanonical_varint(output: &mut Vec<u8>, value: u64) {
    let mut canonical = Vec::new();
    push_varint(&mut canonical, value);
    let last = canonical.pop().expect("varint has a terminal byte");
    output.extend_from_slice(&canonical);
    output.push(last | 0x80);
    output.push(0);
}

fn drawable_fixture() -> Vec<u8> {
    let mut point = Vec::new();
    append_fixed32_field(&mut point, 99, 0x1234_5678);
    append_fixed32_field(&mut point, POINT_X_FIELD, 12.5_f32.to_bits());
    append_fixed32_field(&mut point, POINT_Y_FIELD, 24.25_f32.to_bits());

    let mut size = Vec::new();
    append_u32_field(&mut size, 98, 7);
    append_fixed32_field(&mut size, SIZE_WIDTH_FIELD, 96.0_f32.to_bits());
    append_fixed32_field(&mut size, SIZE_HEIGHT_FIELD, 48.0_f32.to_bits());

    let mut geometry = Vec::new();
    append_string_absent(&mut geometry, 20, FieldUpdate::Set("geometry-unknown"));
    append_length_delimited_prefix(&mut geometry, POSITION_FIELD, point.len());
    geometry.extend_from_slice(&point);
    append_length_delimited_prefix(&mut geometry, SIZE_FIELD, size.len());
    geometry.extend_from_slice(&size);
    append_u32_field(&mut geometry, FLAGS_FIELD, 3);
    append_fixed32_field(&mut geometry, ANGLE_FIELD, 15.0_f32.to_bits());

    let mut source = Vec::new();
    append_u32_field(&mut source, 99, 7);
    append_length_delimited_prefix(&mut source, 2, 2);
    source.extend_from_slice(&[0x08, 0x01]);
    append_length_delimited_prefix(&mut source, 3, 2);
    source.extend_from_slice(&[0x08, 0x02]);
    append_length_delimited_prefix(&mut source, GEOMETRY_FIELD, geometry.len());
    source.extend_from_slice(&geometry);
    append_string_absent(
        &mut source,
        HYPERLINK_FIELD,
        FieldUpdate::Set("https://example.test/original"),
    );
    append_bool_absent(&mut source, LOCKED_FIELD, FieldUpdate::Set(false));
    append_u32_field(&mut source, 100, 11);
    append_bool_absent(
        &mut source,
        ASPECT_RATIO_LOCKED_FIELD,
        FieldUpdate::Set(true),
    );
    append_string_absent(
        &mut source,
        ACCESSIBILITY_DESCRIPTION_FIELD,
        FieldUpdate::Set("Original description"),
    );
    source
}

#[test]
fn decode_reports_semantic_geometry_and_properties() {
    let source = drawable_fixture();
    let (snapshot, report) = decode_drawable_archive_with_report(&source, options(&source))
        .expect("fixture should decode");
    let geometry = snapshot.geometry().expect("geometry should be present");
    assert_eq!(geometry.position(), Some(Point::new(12.5, 24.25)));
    assert_eq!(geometry.size(), Some(Size::new(96.0, 48.0)));
    assert_eq!(geometry.flags(), Some(3));
    assert_eq!(geometry.angle(), Some(15.0));
    let properties = snapshot.properties();
    assert_eq!(
        properties.hyperlink_url(),
        Some("https://example.test/original")
    );
    assert_eq!(properties.locked(), Some(false));
    assert_eq!(properties.aspect_ratio_locked(), Some(true));
    assert_eq!(
        properties.accessibility_description(),
        Some("Original description")
    );
    assert_eq!(report.input_bytes(), source.len());
    assert!(report.fields() >= 12);
    // The read path is allocation-free; the rewrite path keeps its field
    // tables and generated cross-check.
    assert_eq!(report.allocations(), 0);
    assert_eq!(report.scratch_bytes(), 0);
    assert!(report.work_bytes() > source.len());
}

#[test]
fn rewrite_splices_known_values_and_retains_unknown_nested_fields() {
    let source = drawable_fixture();
    let output = rewrite_drawable_archive(
        &source,
        GeometryWrite::preserve()
            .set_position(Point::new(100.0, 200.0))
            .set_angle(270.0),
        DrawablePropertiesWrite::preserve().set_accessibility_description("Edited 文本"),
        options(&source),
    )
    .expect("fixture rewrite should succeed");

    assert!(output.changed());
    assert!(
        output
            .bytes()
            .windows(3)
            .any(|window| window == [0x98, 0x06, 7])
    );
    assert!(
        output
            .bytes()
            .windows(4)
            .any(|window| window == [0xA2, 0x01, 0x10, b'g'])
    );
    assert!(
        output
            .bytes()
            .windows(4)
            .any(|window| window == [0x12, 0x02, 0x08, 1])
    );
    assert!(
        output
            .bytes()
            .windows(4)
            .any(|window| window == [0x1A, 0x02, 0x08, 2])
    );
    assert!(
        output
            .bytes()
            .windows(3)
            .any(|window| window == [0x9D, 0x06, 0x78])
    );

    let (snapshot, _) =
        decode_drawable_archive_with_report(output.bytes(), options(output.bytes()))
            .expect("rewritten fixture should decode");
    let geometry = snapshot.geometry().expect("geometry should remain present");
    assert_eq!(geometry.position(), Some(Point::new(100.0, 200.0)));
    assert_eq!(geometry.size(), Some(Size::new(96.0, 48.0)));
    assert_eq!(geometry.flags(), Some(3));
    assert_eq!(geometry.angle(), Some(270.0));
    assert_eq!(snapshot.properties().locked(), Some(false));
    assert_eq!(
        snapshot.properties().accessibility_description(),
        Some("Edited 文本")
    );
}

#[test]
fn preserve_is_exact_and_clear_keeps_unknown_geometry_fields() {
    let source = drawable_fixture();
    let preserved = rewrite_drawable_archive(
        &source,
        GeometryWrite::preserve(),
        DrawablePropertiesWrite::preserve(),
        options(&source),
    )
    .expect("preserve rewrite should succeed");
    assert!(!preserved.changed());
    assert_eq!(preserved.bytes(), source.as_slice());

    let cleared = rewrite_drawable_archive(
        &source,
        GeometryWrite::new(None, None, None, None),
        DrawablePropertiesWrite::new(None, None, None, None),
        options(&source),
    )
    .expect("clear rewrite should succeed");
    assert!(cleared.changed());
    assert!(
        cleared
            .bytes()
            .windows(3)
            .any(|window| window == [0x98, 0x06, 7])
    );
    assert!(
        cleared
            .bytes()
            .windows(3)
            .any(|window| window == [0xA0, 0x06, 11])
    );
    assert!(
        cleared
            .bytes()
            .windows(4)
            .any(|window| window == [0xA2, 0x01, 0x10, b'g'])
    );
    assert!(
        cleared
            .bytes()
            .windows(4)
            .any(|window| window == [0x12, 0x02, 0x08, 1])
    );
    assert!(
        cleared
            .bytes()
            .windows(4)
            .any(|window| window == [0x1A, 0x02, 0x08, 2])
    );
    let snapshot = decode_drawable_archive(cleared.bytes(), options(cleared.bytes()))
        .expect("cleared fixture should decode");
    let geometry = snapshot.geometry().expect("geometry envelope is retained");
    assert_eq!(geometry.position(), None);
    assert_eq!(geometry.size(), None);
    assert_eq!(geometry.flags(), None);
    assert_eq!(geometry.angle(), None);
    assert_eq!(snapshot.properties().hyperlink_url(), None);
}

#[test]
fn exact_replacement_can_create_and_then_remove_all_known_fields() {
    let source = Vec::new();
    let created = rewrite_drawable_archive(
        &source,
        GeometryWrite::new(
            Some(Point::new(1.0, 2.0)),
            Some(Size::new(3.0, 4.0)),
            Some(3),
            Some(45.0),
        ),
        DrawablePropertiesWrite::new(
            Some("https://example.test/new"),
            Some(true),
            Some(false),
            Some("Created description"),
        ),
        options(&source),
    )
    .expect("known fields should be creatable");
    let snapshot = decode_drawable_archive(created.bytes(), options(created.bytes()))
        .expect("created fields should decode");
    let geometry = snapshot.geometry().expect("created geometry should exist");
    assert_eq!(geometry.position(), Some(Point::new(1.0, 2.0)));
    assert_eq!(geometry.size(), Some(Size::new(3.0, 4.0)));
    assert_eq!(geometry.flags(), Some(3));
    assert_eq!(geometry.angle(), Some(45.0));
    assert_eq!(snapshot.properties().locked(), Some(true));

    let cleared = rewrite_drawable_archive(
        created.bytes(),
        GeometryWrite::new(None, None, None, None),
        DrawablePropertiesWrite::new(None, None, None, None),
        options(created.bytes()),
    )
    .expect("created fields should be removable");
    assert_eq!(cleared.bytes(), &[0x0A, 0x00]);

    let envelope_removed = rewrite_drawable_archive(
        created.bytes(),
        GeometryWrite::new(None, None, None, None).remove_envelope(),
        DrawablePropertiesWrite::new(None, None, None, None),
        options(created.bytes()),
    )
    .expect("the explicitly absent geometry envelope should be restorable");
    assert!(envelope_removed.changed());
    assert!(envelope_removed.bytes().is_empty());
}

#[test]
fn exact_execution_limits_are_checked_before_replay() {
    let source = drawable_fixture();
    let prepared = prepare_drawable_archive_rewrite(
        &source,
        GeometryWrite::preserve().set_flags(9),
        DrawablePropertiesWrite::preserve(),
        options(&source),
    )
    .expect("rewrite should be admitted");
    let requirements = prepared.requirements();
    let mut limits = requirements.exact();
    limits.output_bytes = limits.output_bytes.saturating_sub(1);
    let error = prepared
        .execute(limits)
        .expect_err("output ceiling should reject before replay");
    assert!(matches!(
        error.resource_limit(),
        Some(DecodeLimit::OutputBytes { .. })
    ));
}

#[test]
fn buffa_traversal_limits_are_charged_before_projection() {
    let source = drawable_fixture();
    let constrained = options(&source).with_max_allocations(8);
    // The read path allocates nothing; the rewrite scan still precharges
    // its generated cross-check traversals.
    decode_drawable_archive(&source, constrained).expect("allocation-free read");
    let error = prepare_drawable_archive_rewrite(
        &source,
        GeometryWrite::preserve(),
        DrawablePropertiesWrite::preserve(),
        constrained,
    )
    .expect_err("the final Buffa traversal should be precharged");
    assert!(matches!(
        error.resource_limit(),
        Some(DecodeLimit::Allocations { .. })
    ));
}

#[test]
fn malformed_known_fields_are_rejected() {
    let mut source = Vec::new();
    append_u32_field(&mut source, LOCKED_FIELD, 2);
    let error = decode_drawable_archive(&source, options(&source))
        .expect_err("noncanonical bool should be rejected");
    assert!(error.resource_limit().is_none());

    let mut duplicate = Vec::new();
    append_bool_absent(&mut duplicate, LOCKED_FIELD, FieldUpdate::Set(false));
    append_bool_absent(&mut duplicate, LOCKED_FIELD, FieldUpdate::Set(true));
    assert!(decode_drawable_archive(&duplicate, options(&duplicate)).is_err());
}

#[test]
fn opaque_unknown_noncanonical_framing_is_preserved() {
    let mut source = Vec::new();
    push_noncanonical_varint(&mut source, u64::from(99_u32 << 3));
    push_noncanonical_varint(&mut source, 1);
    push_noncanonical_varint(&mut source, u64::from(100_u32 << 3 | 2));
    push_noncanonical_varint(&mut source, 1);
    source.push(b'x');

    decode_drawable_archive(&source, options(&source))
        .expect("opaque noncanonical fields should be readable");
    let output = rewrite_drawable_archive(
        &source,
        GeometryWrite::preserve(),
        DrawablePropertiesWrite::preserve().set_locked(true),
        options(&source),
    )
    .expect("opaque noncanonical fields should survive a rewrite");
    assert!(
        output
            .bytes()
            .windows(5)
            .any(|window| { window == [0x98, 0x86, 0x00, 0x81, 0x00] })
    );
    assert!(
        output
            .bytes()
            .windows(6)
            .any(|window| { window == [0xA2, 0x86, 0x00, 0x81, 0x00, b'x'] })
    );
    assert!(
        output
            .bytes()
            .windows(2)
            .any(|window| window == [0x28, 0x01])
    );
}

#[test]
fn known_noncanonical_keys_lengths_and_values_are_rejected() {
    let mut key = Vec::new();
    push_noncanonical_varint(&mut key, u64::from(LOCKED_FIELD << 3));
    key.push(0);
    assert!(decode_drawable_archive(&key, options(&key)).is_err());

    let mut length = vec![0x42];
    push_noncanonical_varint(&mut length, 1);
    length.push(b'x');
    assert!(decode_drawable_archive(&length, options(&length)).is_err());

    let mut value = vec![0x28];
    push_noncanonical_varint(&mut value, 1);
    assert!(decode_drawable_archive(&value, options(&value)).is_err());
}

#[test]
fn large_keys_are_rejected_before_narrowing_and_groups_match() {
    let mut large_key = vec![0xff; 9];
    large_key.push(0x01);
    assert!(decode_drawable_archive(&large_key, options(&large_key)).is_err());

    let mut large_group_child = Vec::new();
    push_varint(&mut large_group_child, u64::from(99_u32 << 3 | 3));
    large_group_child.extend_from_slice(&large_key);
    assert!(decode_drawable_archive(&large_group_child, options(&large_group_child)).is_err());

    let mut mismatched_group = Vec::new();
    push_varint(&mut mismatched_group, u64::from(99_u32 << 3 | 3));
    push_varint(&mut mismatched_group, u64::from(100_u32 << 3 | 4));
    assert!(decode_drawable_archive(&mismatched_group, options(&mismatched_group)).is_err());
}
