use super::{
    DecodeOptions, MovieCaptionSlot, MovieCaptionWrite, WireResourceLimit, decode_movie_caption,
    decode_movie_caption_with_report, output_allocations, reset_output_allocations,
    rewrite_movie_caption_with_report,
};

fn options(source: &[u8]) -> DecodeOptions {
    DecodeOptions::new(source.len(), 256, source.len().saturating_mul(128), 16)
        .with_max_output_bytes(source.len().saturating_mul(4).max(source.len()))
}

fn source() -> Vec<u8> {
    // MovieArchive.super -> DrawableArchive.{title,caption} -> Reference.
    vec![
        0x0a, 0x0c, 0x52, 0x06, 0x98, 0x06, 0x81, 0x00, 0x08, 0x07, 0x5a, 0x02, 0x08, 0x08,
    ]
}

#[test]
fn decodes_required_super_and_both_optional_edges() {
    let bytes = source();
    let snapshot = decode_movie_caption(&bytes, options(&bytes)).expect("valid movie edge");
    assert!(snapshot.has_drawable());
    assert_eq!(snapshot.title_identifier(), Some(7));
    assert_eq!(snapshot.caption_identifier(), Some(8));
}

#[test]
fn missing_super_is_rejected() {
    let error = decode_movie_caption(&[], DecodeOptions::new(1, 8, 8, 4))
        .expect_err("MovieArchive.super is required");
    assert_eq!(
        error.missing_required_field(),
        Some("TSD.MovieArchive.super")
    );
}

#[test]
fn rewrites_title_or_caption_and_preserves_unknown_wire() {
    let bytes = source();
    let (title_output, title_report) = rewrite_movie_caption_with_report(
        &bytes,
        MovieCaptionWrite::for_slot(MovieCaptionSlot::Title, 130),
        options(&bytes),
    )
    .expect("title rewrite");
    let title = decode_movie_caption(&title_output, options(&title_output)).expect("readback");
    assert_eq!(title.title_identifier(), Some(130));
    assert_eq!(title.caption_identifier(), Some(8));
    assert!(
        title_output
            .windows(4)
            .any(|window| window == [0x98, 0x06, 0x81, 0x00])
    );
    assert_eq!(title_report.output_bytes(), title_output.len());

    let (caption_output, _) = rewrite_movie_caption_with_report(
        &bytes,
        MovieCaptionWrite::caption(0x1_0000_0000),
        options(&bytes),
    )
    .expect("caption rewrite");
    let caption =
        decode_movie_caption(&caption_output, options(&caption_output)).expect("caption readback");
    assert_eq!(caption.title_identifier(), Some(7));
    assert_eq!(caption.caption_identifier(), Some(0x1_0000_0000));
    assert!(
        caption_output
            .windows(4)
            .any(|window| window == [0x98, 0x06, 0x81, 0x00])
    );
}

#[test]
fn malformed_known_edges_fail_closed() {
    let duplicate = [0x0a, 0x0a, 0x5a, 0x02, 0x08, 0x01, 0x5a, 0x02, 0x08, 0x02];
    assert!(decode_movie_caption(&duplicate, options(&duplicate)).is_err());

    let wrong_wire = [0x0a, 0x02, 0x58, 0x01];
    assert!(decode_movie_caption(&wrong_wire, options(&wrong_wire)).is_err());

    let noncanonical_id = [0x0a, 0x04, 0x5a, 0x03, 0x08, 0x81, 0x00];
    assert!(decode_movie_caption(&noncanonical_id, options(&noncanonical_id)).is_err());
}

#[test]
fn unknown_groups_and_overlong_scalars_are_retained() {
    let mut bytes = vec![0x9b, 0x03, 0x08, 0x01, 0x9c, 0x03];
    bytes.extend(source());
    let (output, _) =
        rewrite_movie_caption_with_report(&bytes, MovieCaptionWrite::caption(9), options(&bytes))
            .expect("unknown fields are source-preserved");
    assert!(output.starts_with(&[0x9b, 0x03, 0x08, 0x01, 0x9c, 0x03]));
    assert!(
        output
            .windows(4)
            .any(|window| window == [0x98, 0x06, 0x81, 0x00])
    );
    let snapshot = decode_movie_caption(&output, options(&output)).expect("readback");
    assert_eq!(snapshot.caption_identifier(), Some(9));
}

#[test]
fn rewrite_report_replays_its_limits_before_output_allocation() {
    let bytes = source();
    let (_, report) =
        rewrite_movie_caption_with_report(&bytes, MovieCaptionWrite::caption(9), options(&bytes))
            .expect("baseline rewrite");
    let exact = DecodeOptions::new(
        report.input_bytes(),
        report.fields(),
        report.work_bytes(),
        report.max_depth().max(1),
    )
    .with_max_output_bytes(report.output_bytes());
    reset_output_allocations();
    let (_, replay) =
        rewrite_movie_caption_with_report(&bytes, MovieCaptionWrite::caption(9), exact)
            .expect("exact report limits replay");
    assert_eq!(replay.output_bytes(), report.output_bytes());
    assert_eq!(output_allocations(), 1);

    let too_small = exact.with_max_output_bytes(report.output_bytes().saturating_sub(1));
    reset_output_allocations();
    let error = rewrite_movie_caption_with_report(&bytes, MovieCaptionWrite::caption(9), too_small)
        .expect_err("output limit");
    assert!(error.output_limit_values().is_some());
    assert_eq!(output_allocations(), 0);
}

#[test]
fn decode_report_exposes_bounded_projection_usage() {
    let bytes = source();
    let (_, report) =
        decode_movie_caption_with_report(&bytes, options(&bytes)).expect("decode report");
    assert_eq!(report.input_bytes(), bytes.len());
    assert!(report.fields() >= 6);
    assert!(report.work_bytes() >= bytes.len());
    assert!(report.max_depth() >= 1);
    let _ = WireResourceLimit::Bytes {
        observed: 0,
        maximum: 1,
    };
}
