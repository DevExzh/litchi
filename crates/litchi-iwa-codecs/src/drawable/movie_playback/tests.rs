use super::*;

fn source() -> Vec<u8> {
    let mut bytes = Vec::new();
    bytes.extend_from_slice(&[0x0a, 0x00]);
    bytes.extend_from_slice(&[0x1d, 0, 0, 0, 0]);
    bytes.extend_from_slice(&[0x25, 0, 0, 0xc0, 0x3f]);
    bytes.extend_from_slice(&[0x2d, 0, 0, 0x80, 0x3f]);
    bytes.extend_from_slice(&[0x3d, 0, 0, 0x80, 0x3f]);
    bytes.extend_from_slice(&[0xc0, 0x01, 0x00]);
    bytes
}

#[test]
fn decodes_and_preserves_unknowns() {
    let mut bytes = source();
    bytes.extend_from_slice(&[
        0x98, 0x06, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0x00,
    ]);
    let snapshot = decode_movie_playback(&bytes, DecodeOptions::for_source(&bytes)).unwrap();
    assert_eq!(snapshot.end_time, 1.5);
    let replacement =
        MoviePlaybackWrite::from_values(Some(0.25), 2.0, Some(0.5), Some(1), Some(0.75));
    let changed = rewrite_movie_playback(
        &bytes,
        replacement,
        DecodeOptions::for_source(&bytes).with_max_output_bytes(1024),
    )
    .unwrap();
    assert!(changed.ends_with(&[
        0x98, 0x06, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0x00
    ]));
    let restored = rewrite_movie_playback(
        &changed,
        MoviePlaybackWrite::from_values(Some(0.0), 1.5, Some(1.0), Some(0), Some(1.0)),
        DecodeOptions::for_source(&changed).with_max_output_bytes(1024),
    )
    .unwrap();
    assert_eq!(restored, bytes);
}

#[test]
fn empty_unknown_group_replays_with_exact_limits() {
    let mut bytes = source();
    bytes.extend_from_slice(&[0x53, 0x54]);
    let options = DecodeOptions::for_source(&bytes).with_max_output_bytes(1024);
    let prepared =
        prepare_movie_playback_rewrite(&bytes, MoviePlaybackWrite::new(2.0), options).unwrap();
    let requirements = prepared.execution_requirements();
    assert_eq!(requirements.max_depth, 2);
    let output = prepared.execute(requirements.exact()).unwrap();
    assert!(output.output().ends_with(&[0x53, 0x54]));
}

#[test]
fn prepared_limits_replay_exactly() {
    let bytes = source();
    let prepared = prepare_movie_playback_rewrite(
        &bytes,
        MoviePlaybackWrite::new(2.0),
        DecodeOptions::for_source(&bytes).with_max_output_bytes(1024),
    )
    .unwrap();
    let requirements = prepared.execution_requirements();
    let output = prepared.execute(requirements.exact()).unwrap();
    assert_eq!(output.output().len(), requirements.output_bytes);
    assert!(
        prepared
            .execute(
                requirements
                    .exact()
                    .with_output_bytes(requirements.output_bytes - 1)
            )
            .is_err()
    );
    assert!(
        prepared
            .execute(requirements.exact().with_fields(requirements.fields - 1))
            .is_err()
    );
    assert!(
        prepared
            .execute(
                requirements
                    .exact()
                    .with_work_bytes(requirements.work_bytes - 1)
            )
            .is_err()
    );
    let prepare_report = prepared.prepare_report();
    assert!(prepare_report.allocations() > 0);
    assert!(prepare_report.scratch_bytes() > 0);
    let (_, decode_report) =
        decode_movie_playback_with_report(&bytes, DecodeOptions::for_source(&bytes)).unwrap();
    assert_eq!(prepare_report.fields(), decode_report.fields());
    assert_eq!(prepare_report.work_bytes(), decode_report.work_bytes());
    let output = prepared.execute(requirements.exact()).unwrap();
    assert_eq!(output.report().fields(), requirements.fields);
    assert_eq!(output.report().work_bytes(), requirements.work_bytes);
    assert_eq!(output.report().max_depth(), requirements.max_depth);
    assert_eq!(output.report().allocations(), requirements.allocations);
    assert_eq!(
        output.report().retained_bytes(),
        requirements.retained_bytes
    );
    assert_eq!(output.report().scratch_bytes(), requirements.scratch_bytes);
}

#[test]
fn prepared_requirements_reject_every_execution_axis_before_emission() {
    let bytes = source();
    let prepared = prepare_movie_playback_rewrite(
        &bytes,
        MoviePlaybackWrite::from_values(Some(0.25), 2.0, Some(0.5), Some(1), Some(0.75)),
        DecodeOptions::for_source(&bytes).with_max_output_bytes(1024),
    )
    .unwrap();
    let requirements = prepared.execution_requirements();
    let cases = [
        (
            "output",
            requirements
                .exact()
                .with_output_bytes(requirements.output_bytes.saturating_sub(1)),
            DecodeLimit::OutputBytes,
        ),
        (
            "fields",
            requirements
                .exact()
                .with_fields(requirements.fields.saturating_sub(1)),
            DecodeLimit::Fields,
        ),
        (
            "work",
            requirements
                .exact()
                .with_work_bytes(requirements.work_bytes.saturating_sub(1)),
            DecodeLimit::Work,
        ),
        (
            "depth",
            requirements
                .exact()
                .with_max_depth(requirements.max_depth.saturating_sub(1)),
            DecodeLimit::Nesting,
        ),
        (
            "allocations",
            requirements
                .exact()
                .with_allocations(requirements.allocations.saturating_sub(1)),
            DecodeLimit::Allocations,
        ),
        (
            "retained",
            requirements
                .exact()
                .with_retained_bytes(requirements.retained_bytes.saturating_sub(1)),
            DecodeLimit::Retained,
        ),
        (
            "scratch",
            requirements
                .exact()
                .with_scratch_bytes(requirements.scratch_bytes.saturating_sub(1)),
            DecodeLimit::Scratch,
        ),
    ];
    for (label, limits, expected) in cases {
        let error = prepared.execute(limits).unwrap_err();
        assert_eq!(error.limit_kind(), Some(expected), "{label}");
    }
}

#[test]
fn prepared_custom_depth_and_input_limits_are_replayed_before_scan() {
    let mut bytes = source();
    bytes.extend_from_slice(&[0x53, 0x53, 0x53, 0x08, 0x01, 0x54, 0x54, 0x54]);
    let options = DecodeOptions::for_source(&bytes).with_recursion_limit(4);
    let prepared =
        prepare_movie_playback_rewrite(&bytes, MoviePlaybackWrite::new(2.0), options).unwrap();
    assert_eq!(prepared.prepare_report().max_depth(), 4);
    let requirements = prepared.execution_requirements();
    let output = prepared.execute(requirements.exact()).unwrap();
    assert_eq!(output.report().max_depth(), requirements.max_depth);
    let too_shallow = DecodeOptions::for_source(&bytes).with_recursion_limit(3);
    assert_eq!(
        decode_movie_playback(&bytes, too_shallow)
            .unwrap_err()
            .limit_kind(),
        Some(DecodeLimit::Nesting)
    );
    assert_eq!(
        decode_movie_playback(
            &bytes,
            DecodeOptions::for_source(&bytes).with_max_input_bytes(bytes.len().saturating_sub(1)),
        )
        .unwrap_err()
        .limit_kind(),
        Some(DecodeLimit::InputBytes)
    );
}

#[test]
fn rejects_conflicts_and_noncanonical_known_varints() {
    let mut conflict = source();
    conflict.extend_from_slice(&[0xc0, 0x01, 0x01]);
    assert!(decode_movie_playback(&conflict, DecodeOptions::for_source(&conflict)).is_err());
    let mut noncanonical = source();
    noncanonical.extend_from_slice(&[0xc0, 0x01, 0x80, 0x00]);
    assert!(
        decode_movie_playback(&noncanonical, DecodeOptions::for_source(&noncanonical)).is_err()
    );
}

#[test]
fn balanced_unknown_group_at_eof_is_retained() {
    let mut bytes = source();
    bytes.extend_from_slice(&[0x53, 0x08, 0x01, 0x54]);
    let snapshot = decode_movie_playback(&bytes, DecodeOptions::for_source(&bytes)).unwrap();
    let write = MoviePlaybackWrite::from_values(
        snapshot.start_time,
        snapshot.end_time,
        snapshot.poster_time,
        snapshot.loop_mode,
        snapshot.volume,
    );
    let output = rewrite_movie_playback(
        &bytes,
        write,
        DecodeOptions::for_source(&bytes).with_max_output_bytes(bytes.len() + 64),
    )
    .unwrap();
    assert!(output.ends_with(&[0x53, 0x08, 0x01, 0x54]));
}

#[test]
fn modern_negative_loop_uses_sign_extended_canonical_varint() {
    let mut bytes = vec![0x0a, 0x00, 0x25, 0x00, 0x00, 0x80, 0x3f, 0xc0, 0x01];
    bytes.extend_from_slice(&[0xff, 0xff, 0xff, 0xff, 0xff, 0xff, 0xff, 0xff, 0xff, 0x01]);
    let snapshot = decode_movie_playback(&bytes, DecodeOptions::for_source(&bytes)).unwrap();
    assert_eq!(snapshot.loop_mode, Some(-1));
    let output = rewrite_movie_playback(
        &bytes,
        MoviePlaybackWrite::from_values(None, 1.0, None, Some(-1), None),
        DecodeOptions::for_source(&bytes).with_max_output_bytes(bytes.len() + 32),
    )
    .unwrap();
    assert_eq!(output, bytes);
}
