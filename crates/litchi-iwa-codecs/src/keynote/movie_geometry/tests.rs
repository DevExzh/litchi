use super::*;

fn source() -> Vec<u8> {
    source_with_transform(true)
}

fn source_without_transform() -> Vec<u8> {
    source_with_transform(false)
}

fn source_with_transform(include_transform: bool) -> Vec<u8> {
    source_with_optional_transform(
        include_transform.then_some(7),
        include_transform.then_some(1.0),
    )
}

fn source_with_optional_transform(flags: Option<u32>, angle: Option<f32>) -> Vec<u8> {
    fn varint(mut value: usize) -> Vec<u8> {
        let mut bytes = Vec::new();
        while value >= 0x80 {
            bytes.push((value as u8) | 0x80);
            value >>= 7;
        }
        bytes.push(value as u8);
        bytes
    }
    fn length(number: u8, payload: &[u8]) -> Vec<u8> {
        let mut bytes = vec![number << 3 | 2];
        bytes.extend(varint(payload.len()));
        bytes.extend_from_slice(payload);
        bytes
    }
    fn fixed(number: u8, value: f32) -> Vec<u8> {
        let mut bytes = vec![number << 3 | 5];
        bytes.extend_from_slice(&value.to_le_bytes());
        bytes
    }
    let mut point = fixed(1, 0.0);
    point.extend(fixed(2, 0.0));
    let mut size = fixed(1, 640.0);
    size.extend(fixed(2, 480.0));
    let mut geometry = length(1, &point);
    geometry.extend(length(2, &size));
    if let Some(flags) = flags {
        geometry.extend([0x18]);
        geometry.extend(varint(flags as usize));
    }
    if let Some(angle) = angle {
        geometry.extend(fixed(4, angle));
    }
    let drawable = length(1, &geometry);
    length(1, &drawable)
}

fn position_source(size: Option<(f32, f32)>) -> Vec<u8> {
    position_source_with_fields(size, true, true, true)
}

fn position_source_with_fields(
    size: Option<(f32, f32)>,
    include_position: bool,
    include_x: bool,
    include_y: bool,
) -> Vec<u8> {
    fn varint(mut value: usize) -> Vec<u8> {
        let mut bytes = Vec::new();
        while value >= 0x80 {
            bytes.push((value as u8) | 0x80);
            value >>= 7;
        }
        bytes.push(value as u8);
        bytes
    }
    fn length(number: u8, payload: &[u8]) -> Vec<u8> {
        let mut bytes = vec![number << 3 | 2];
        bytes.extend(varint(payload.len()));
        bytes.extend_from_slice(payload);
        bytes
    }
    fn fixed(number: u8, value: f32) -> Vec<u8> {
        let mut bytes = vec![number << 3 | 5];
        bytes.extend_from_slice(&value.to_le_bytes());
        bytes
    }

    let mut point = Vec::new();
    if include_x {
        point.extend(fixed(1, 3.25));
    }
    if include_y {
        point.extend(fixed(2, -4.5));
    }
    point.extend([0x98, 0x06, 0x01]);
    let mut geometry = Vec::new();
    if include_position {
        geometry.extend(length(1, &point));
    }
    if let Some((width, height)) = size {
        let mut size = fixed(1, width);
        size.extend(fixed(2, height));
        geometry.extend(length(2, &size));
    }
    geometry.extend([0x18, 0x07]);
    geometry.extend([0x25, 0x00, 0x00, 0x80, 0x3f]);
    geometry.extend([0x98, 0x06, 0x02]);
    let mut drawable = length(1, &geometry);
    drawable.extend([0x10, 0x09]);
    let mut source = length(1, &drawable);
    source.extend([0x18, 0x01]);
    source
}

#[test]
fn transform_projection_preserves_optional_presence_and_values() {
    let bytes = source();
    let transform = decode_movie_transform(&bytes, DecodeOptions::for_source(&bytes)).unwrap();
    assert_eq!(transform.flags(), Some(7));
    assert_eq!(transform.angle_degrees(), Some(1.0));
    assert_eq!(transform.angle(), Some(1.0));

    let absent = source_without_transform();
    assert_eq!(
        decode_movie_transform(&absent, DecodeOptions::for_source(&absent)).unwrap(),
        MovieTransformSnapshot {
            flags: None,
            angle_degrees: None,
        }
    );
}

#[test]
fn transform_rewrite_updates_only_known_scalars_and_preserves_unknowns() {
    let mut bytes = source();
    let unknown = [
        0x98, 0x06, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0,
    ];
    bytes.extend_from_slice(&unknown);
    let output = rewrite_movie_transform(
        &bytes,
        MovieTransformWrite::with_updates(TransformField::set(9), TransformField::set(225.5)),
        DecodeOptions::for_source(&bytes),
    )
    .unwrap();
    assert!(output.ends_with(&unknown));
    assert_eq!(
        decode_movie_transform(&output, DecodeOptions::for_source(&output)).unwrap(),
        MovieTransformSnapshot {
            flags: Some(9),
            angle_degrees: Some(225.5),
        }
    );
    assert_eq!(
        decode_movie_geometry(&bytes, DecodeOptions::for_source(&bytes)).unwrap(),
        decode_movie_geometry(&output, DecodeOptions::for_source(&output)).unwrap()
    );
}

#[test]
fn empty_group_at_deepest_level_replays_with_exact_limits() {
    // Movie super > drawable > geometry > size, with an empty unknown
    // group after the size's width and height fields.
    let point = [0x0d, 0, 0, 0, 0, 0x15, 0, 0, 0, 0];
    let mut size = vec![0x0d, 0, 0, 0x20, 0x44, 0x15, 0, 0, 0xf0, 0x43];
    size.extend_from_slice(&[0x53, 0x54]);
    let mut geometry = vec![0x0a, u8::try_from(point.len()).unwrap()];
    geometry.extend_from_slice(&point);
    geometry.extend_from_slice(&[0x12, u8::try_from(size.len()).unwrap()]);
    geometry.extend_from_slice(&size);
    let mut drawable = vec![0x0a, u8::try_from(geometry.len()).unwrap()];
    drawable.extend_from_slice(&geometry);
    let mut bytes = vec![0x0a, u8::try_from(drawable.len()).unwrap()];
    bytes.extend_from_slice(&drawable);

    let prepared = prepare_movie_transform_rewrite(
        &bytes,
        MovieTransformWrite::preserve(),
        DecodeOptions::for_source(&bytes),
    )
    .unwrap();
    let requirements = prepared.execution_requirements();
    assert_eq!(requirements.max_depth, 5);
    let output = prepared.execute(requirements.exact()).unwrap();
    assert_eq!(output.as_bytes(), bytes.as_slice());
}

#[test]
fn transform_rewrite_can_clear_or_append_optional_fields() {
    let bytes = source();
    let cleared = rewrite_movie_transform(
        &bytes,
        MovieTransformWrite::with_updates(TransformField::clear(), TransformField::clear()),
        DecodeOptions::for_source(&bytes),
    )
    .unwrap();
    assert_eq!(
        decode_movie_transform(&cleared, DecodeOptions::for_source(&cleared)).unwrap(),
        MovieTransformSnapshot {
            flags: None,
            angle_degrees: None,
        }
    );

    let absent = source_without_transform();
    let appended = rewrite_movie_transform(
        &absent,
        MovieTransformWrite::new(Some(4), Some(90.0)),
        DecodeOptions::for_source(&absent),
    )
    .unwrap();
    assert_eq!(
        decode_movie_transform(&appended, DecodeOptions::for_source(&appended)).unwrap(),
        MovieTransformSnapshot {
            flags: Some(4),
            angle_degrees: Some(90.0),
        }
    );
}

#[test]
fn transform_rewrite_replays_candidate_accounting_for_optional_presence() {
    for (source_flags, source_angle) in [
        (None, None),
        (Some(7), None),
        (None, Some(1.0)),
        (Some(7), Some(1.0)),
    ] {
        let bytes = source_with_optional_transform(source_flags, source_angle);
        let options = DecodeOptions::for_source(&bytes);
        for flags in [
            TransformField::Preserve,
            TransformField::Set(0x24),
            TransformField::Clear,
        ] {
            for angle in [
                TransformField::Preserve,
                TransformField::Set(180.0),
                TransformField::Clear,
            ] {
                let write = MovieTransformWrite::with_updates(flags, angle);
                let prepared = prepare_movie_transform_rewrite(&bytes, write, options).unwrap();
                let requirements = prepared.execution_requirements();
                let source_report = prepared.prepare_report();
                let output = prepared.execute(requirements.exact()).unwrap();
                let (_, candidate_report) = decode_movie_transform_with_report(
                    output.output(),
                    DecodeOptions::for_source(output.output()),
                )
                .unwrap();
                assert_eq!(
                    candidate_report.fields(),
                    requirements.fields - source_report.fields()
                );
                assert!(
                    requirements.work_bytes
                        >= source_report
                            .work_bytes()
                            .saturating_add(candidate_report.work_bytes())
                );
                assert!(
                    requirements.allocations
                        >= source_report
                            .allocations()
                            .saturating_add(candidate_report.allocations())
                );
                assert!(requirements.retained_bytes >= output.output().len());
                assert!(
                    requirements.scratch_bytes
                        >= source_report
                            .scratch_bytes()
                            .saturating_add(candidate_report.scratch_bytes())
                );
                assert_eq!(candidate_report.max_depth(), requirements.max_depth);
            }
        }
    }
}

#[test]
fn transform_preserve_is_an_exact_noop_and_prepared_limits_are_replayed() {
    let bytes = source();
    let options = DecodeOptions::for_source(&bytes);
    assert_eq!(
        rewrite_movie_transform(&bytes, MovieTransformWrite::preserve(), options).unwrap(),
        bytes
    );
    let prepared = prepare_movie_transform_rewrite(
        &bytes,
        MovieTransformWrite::new(Some(11), Some(180.0)),
        options,
    )
    .unwrap();
    let requirements = prepared.execution_requirements();
    assert!(requirements.allocations > BUFFA_LOGICAL_ALLOCATIONS);
    assert!(requirements.retained_bytes > requirements.output_bytes);
    assert!(
        prepared
            .execute(
                requirements
                    .exact()
                    .with_output_bytes(requirements.output_bytes.saturating_sub(1))
            )
            .is_err()
    );
    assert!(
        prepared
            .execute(
                requirements
                    .exact()
                    .with_allocations(requirements.allocations.saturating_sub(1))
            )
            .is_err()
    );
    assert!(
        prepared
            .execute(
                requirements
                    .exact()
                    .with_retained_bytes(requirements.retained_bytes.saturating_sub(1))
            )
            .is_err()
    );
    assert!(
        prepared
            .execute(
                requirements
                    .exact()
                    .with_scratch_bytes(requirements.scratch_bytes.saturating_sub(1))
            )
            .is_err()
    );
    let output = prepared.execute(requirements.exact()).unwrap();
    assert!(output.report().changed());
}

#[test]
fn transform_known_fields_reject_duplicate_noncanonical_wrong_wire_and_nonfinite() {
    let mut duplicate = source();
    let flags = duplicate
        .windows(2)
        .position(|window| window == [0x18, 0x07])
        .unwrap();
    duplicate.splice(flags..flags, [0x18, 0x08]);
    assert!(decode_movie_transform(&duplicate, DecodeOptions::for_source(&duplicate)).is_err());

    let mut noncanonical = source();
    let flags = noncanonical
        .windows(2)
        .position(|window| window == [0x18, 0x07])
        .unwrap();
    noncanonical.splice(flags..flags + 2, [0x18, 0x87, 0x00]);
    assert!(
        decode_movie_transform(&noncanonical, DecodeOptions::for_source(&noncanonical)).is_err()
    );

    let mut wrong_wire = source();
    let angle = wrong_wire.iter().position(|value| *value == 0x25).unwrap();
    wrong_wire[angle] = 0x20;
    assert!(decode_movie_transform(&wrong_wire, DecodeOptions::for_source(&wrong_wire)).is_err());

    let mut nonfinite = source();
    let angle = nonfinite.iter().position(|value| *value == 0x25).unwrap();
    nonfinite[angle + 1..angle + 5].copy_from_slice(&f32::NAN.to_le_bytes());
    assert!(decode_movie_transform(&nonfinite, DecodeOptions::for_source(&nonfinite)).is_err());
}

#[test]
fn reads_and_rewrites_geometry_without_losing_unknowns() {
    let mut bytes = source();
    bytes.extend_from_slice(&[
        0x98, 0x06, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0,
    ]);
    let snapshot = decode_movie_geometry(&bytes, DecodeOptions::for_source(&bytes)).unwrap();
    assert_eq!(snapshot.size(), Size::new(640.0, 480.0));
    let output = rewrite_movie_geometry(
        &bytes,
        MovieGeometryWrite::from_values(10.0, -4.0, 800.0, 600.0),
        DecodeOptions::for_source(&bytes),
    )
    .unwrap();
    assert!(output.ends_with(&[
        0x98, 0x06, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0
    ]));
    assert_eq!(
        decode_movie_geometry(&output, DecodeOptions::for_source(&output)).unwrap(),
        MovieGeometrySnapshot {
            position: Point::new(10.0, -4.0),
            size: Size::new(800.0, 600.0)
        }
    );
}

#[test]
fn balanced_unknown_group_is_preserved() {
    let mut bytes = source();
    bytes.extend_from_slice(&[0x53, 0x08, 0x01, 0x54]);
    let output = rewrite_movie_geometry(
        &bytes,
        MovieGeometryWrite::from_values(1.0, 2.0, 3.0, 4.0),
        DecodeOptions::for_source(&bytes),
    )
    .unwrap();
    assert!(output.ends_with(&[0x53, 0x08, 0x01, 0x54]));
}

#[test]
fn prepared_limits_are_checked_before_execute() {
    let bytes = source();
    let prepared = prepare_movie_geometry_rewrite(
        &bytes,
        MovieGeometryWrite::from_values(1.0, 2.0, 3.0, 4.0),
        DecodeOptions::for_source(&bytes),
    )
    .unwrap();
    let requirements = prepared.execution_requirements();
    assert!(requirements.allocations > BUFFA_LOGICAL_ALLOCATIONS);
    assert!(requirements.retained_bytes > requirements.output_bytes);
    assert!(
        prepared
            .execute(
                requirements
                    .exact()
                    .with_output_bytes(requirements.output_bytes.saturating_sub(1))
            )
            .is_err()
    );
    assert!(
        prepared
            .execute(
                requirements
                    .exact()
                    .with_allocations(requirements.allocations.saturating_sub(1))
            )
            .is_err()
    );
    assert!(
        prepared
            .execute(
                requirements
                    .exact()
                    .with_retained_bytes(requirements.retained_bytes.saturating_sub(1))
            )
            .is_err()
    );
    assert!(
        prepared
            .execute(
                requirements
                    .exact()
                    .with_scratch_bytes(requirements.scratch_bytes.saturating_sub(1))
            )
            .is_err()
    );
    let output = prepared.execute(requirements.exact()).unwrap();
    assert_eq!(output.report().output_bytes(), requirements.output_bytes);
}

#[test]
fn rejects_partial_nonfinite_and_nonpositive_values() {
    let mut missing = source();
    missing[6] = 0x08;
    assert!(decode_movie_geometry(&missing, DecodeOptions::for_source(&missing)).is_err());
    let mut bad_size = source();
    bad_size[20..24].copy_from_slice(&0f32.to_le_bytes());
    assert!(decode_movie_geometry(&bad_size, DecodeOptions::for_source(&bad_size)).is_err());
    let nan = MovieGeometryWrite::from_values(0.0, 0.0, f32::NAN, 1.0);
    let bytes = source();
    assert!(
        prepare_movie_geometry_rewrite(&bytes, nan, DecodeOptions::for_source(&bytes)).is_err()
    );
}

#[test]
fn position_read_and_rewrite_preserve_absent_or_zero_size_and_all_other_spans() {
    for size in [None, Some((0.0, 0.0))] {
        let bytes = position_source(size);
        let options = DecodeOptions::for_source(&bytes);
        assert_eq!(
            decode_movie_position(&bytes, options).unwrap(),
            Point::new(3.25, -4.5)
        );
        let output = rewrite_movie_position(
            &bytes,
            MoviePositionWrite::from_values(18.5, -22.25),
            options,
        )
        .unwrap();
        let mut expected = bytes.clone();
        let old_x = 3.25f32.to_le_bytes();
        let old_y = (-4.5f32).to_le_bytes();
        let new_x = 18.5f32.to_le_bytes();
        let new_y = (-22.25f32).to_le_bytes();
        let x = expected
            .windows(5)
            .position(|window| window == [0x0d, old_x[0], old_x[1], old_x[2], old_x[3]])
            .unwrap();
        expected[x + 1..x + 5].copy_from_slice(&new_x);
        let y = expected
            .windows(5)
            .position(|window| window == [0x15, old_y[0], old_y[1], old_y[2], old_y[3]])
            .unwrap();
        expected[y + 1..y + 5].copy_from_slice(&new_y);
        assert_eq!(output, expected);
        assert_eq!(
            decode_movie_position(&output, DecodeOptions::for_source(&output)).unwrap(),
            Point::new(18.5, -22.25)
        );
    }
}

#[test]
fn position_preparation_replays_complete_limits_and_exact_noop() {
    let bytes = position_source(None);
    let options = DecodeOptions::for_source(&bytes);
    let prepared = prepare_movie_position_rewrite(
        &bytes,
        MoviePositionWrite::from_values(18.5, -22.25),
        options,
    )
    .unwrap();
    let requirements = prepared.execution_requirements();
    let output = prepared.execute(requirements.exact()).unwrap();
    assert!(output.report().changed());
    assert_eq!(output.report().output_bytes(), bytes.len());
    assert!(requirements.allocations > BUFFA_LOGICAL_ALLOCATIONS);
    assert!(requirements.retained_bytes > requirements.output_bytes);
    assert!(
        prepared
            .execute(
                requirements
                    .exact()
                    .with_output_bytes(requirements.output_bytes.saturating_sub(1)),
            )
            .is_err()
    );
    assert!(
        prepared
            .execute(
                requirements
                    .exact()
                    .with_fields(requirements.fields.saturating_sub(1)),
            )
            .is_err()
    );
    assert!(
        prepared
            .execute(
                requirements
                    .exact()
                    .with_work_bytes(requirements.work_bytes.saturating_sub(1)),
            )
            .is_err()
    );
    assert!(
        prepared
            .execute(
                requirements
                    .exact()
                    .with_max_depth(requirements.max_depth.saturating_sub(1)),
            )
            .is_err()
    );
    assert!(
        prepare_movie_position_rewrite(
            &bytes,
            MoviePositionWrite::from_values(f32::NAN, 0.0),
            options,
        )
        .is_err()
    );
    assert!(
        prepare_movie_position_rewrite(
            &bytes,
            MoviePositionWrite::from_values(18.5, -22.25),
            options,
        )
        .unwrap()
        .execute(
            requirements
                .exact()
                .with_allocations(requirements.allocations.saturating_sub(1)),
        )
        .is_err()
    );
    assert!(
        prepared
            .execute(
                requirements
                    .exact()
                    .with_retained_bytes(requirements.retained_bytes.saturating_sub(1)),
            )
            .is_err()
    );
    assert!(
        prepared
            .execute(
                requirements
                    .exact()
                    .with_scratch_bytes(requirements.scratch_bytes.saturating_sub(1)),
            )
            .is_err()
    );

    let noop = rewrite_movie_position(&bytes, MoviePositionWrite::from_values(3.25, -4.5), options)
        .unwrap();
    assert_eq!(noop, bytes);
    let prepared_noop = prepare_movie_position_rewrite(
        &bytes,
        MoviePositionWrite::from_values(3.25, -4.5),
        options,
    )
    .unwrap();
    let noop_output = prepared_noop
        .execute(prepared_noop.execution_requirements().exact())
        .unwrap();
    assert!(!noop_output.report().changed());
    assert_eq!(noop_output.output(), bytes.as_slice());
}

#[test]
fn position_rewrite_rejects_missing_position_without_mutating_source() {
    for (include_position, include_x, include_y) in [
        (false, true, true),
        (true, false, true),
        (true, true, false),
    ] {
        let missing =
            position_source_with_fields(Some((0.0, 0.0)), include_position, include_x, include_y);
        let before = missing.clone();
        let options = DecodeOptions::for_source(&missing);
        assert!(decode_movie_position(&missing, options).is_err());
        assert!(
            rewrite_movie_position(&missing, MoviePositionWrite::from_values(1.0, 2.0), options,)
                .is_err()
        );
        assert_eq!(missing, before);
    }
}
