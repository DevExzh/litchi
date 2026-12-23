use super::*;
use buffa::Message as _;

fn geometry() -> Geometry {
    Geometry::new(
        Point::new(12.5, -4.25),
        Size::new(320.0, 180.0),
        Some(0),
        Some(0.0),
    )
}

fn movie_write(poster_data_identifier: Option<u64>) -> MediaArchiveWrite {
    MediaArchiveWrite::movie(
        11,
        17,
        19,
        23,
        29,
        poster_data_identifier,
        geometry(),
        7.5,
        Size::new(1920.0, 1080.0),
        true,
    )
}

fn audio_write() -> MediaArchiveWrite {
    MediaArchiveWrite::audio(11, 17, 19, 23, 29, geometry(), 7.5)
}

fn native_oracle(write: &MediaArchiveWrite) -> Vec<u8> {
    let drawable = litchi_iwa_protos::tsd::DrawableArchive {
        geometry: Some(litchi_iwa_protos::tsd::GeometryArchive {
            position: Some(litchi_iwa_protos::tsp::Point {
                x: write.geometry.position.x,
                y: write.geometry.position.y,
            }),
            size: Some(litchi_iwa_protos::tsp::Size {
                width: write.geometry.size.width,
                height: write.geometry.size.height,
            }),
            flags: write.geometry.flags,
            angle: write.geometry.angle,
        }),
        parent: Some(litchi_iwa_protos::tsp::Reference {
            identifier: write.parent_identifier,
            ..Default::default()
        }),
        exterior_text_wrap: Some(litchi_iwa_protos::tsd::ExteriorTextWrapArchive {
            r#type: Some(4),
            direction: Some(2),
            fit_type: Some(1),
            margin: Some(12.0),
            alpha_threshold: Some(0.5),
            is_html_wrap: Some(false),
        }),
        locked: Some(false),
        aspect_ratio_locked: Some(true),
        title: Some(litchi_iwa_protos::tsp::Reference {
            identifier: write.title_identifier,
            ..Default::default()
        }),
        caption: Some(litchi_iwa_protos::tsp::Reference {
            identifier: write.caption_identifier,
            ..Default::default()
        }),
        title_hidden: Some(false),
        caption_hidden: Some(false),
        ..Default::default()
    };
    let (audio_only, natural_size, poster_data_identifier, alpha_support) = match write.kind {
        MediaKind::Audio => (true, Size::new(0.0, 0.0), None, false),
        MediaKind::Movie {
            poster_data_identifier,
            natural_size,
            poster_image_generated_with_alpha_support,
        } => (
            false,
            natural_size,
            poster_data_identifier,
            poster_image_generated_with_alpha_support,
        ),
    };
    litchi_iwa_protos::tsd::MovieArchive {
        super_: drawable,
        movie_data: Some(litchi_iwa_protos::tsp::DataReference {
            identifier: write.movie_data_identifier,
        }),
        start_time: Some(0.0),
        end_time: Some(write.duration_seconds),
        poster_time: Some(0.0),
        loop_option: Some(litchi_iwa_protos::tsd::movie_archive::MovieLoopOption::None as i32),
        volume: Some(1.0),
        audio_only: Some(audio_only),
        streaming: Some(false),
        plays_across_slides: Some(true),
        poster_image_data: poster_data_identifier
            .map(|identifier| litchi_iwa_protos::tsp::DataReference { identifier }),
        poster_image_generated_with_alpha_support: Some(alpha_support),
        flags: Some(0),
        style: Some(litchi_iwa_protos::tsp::Reference {
            identifier: write.style_identifier,
            ..Default::default()
        }),
        original_size: Some(litchi_iwa_protos::tsp::Size {
            width: natural_size.width,
            height: natural_size.height,
        }),
        natural_size: Some(litchi_iwa_protos::tsp::Size {
            width: natural_size.width,
            height: natural_size.height,
        }),
        ..Default::default()
    }
    .encode_to_vec()
}

fn read_varint(source: &[u8], cursor: &mut usize) -> Option<u64> {
    let mut value = 0u64;
    for shift in (0..70).step_by(7) {
        let byte = *source.get(*cursor)?;
        *cursor += 1;
        value |= u64::from(byte & 0x7f).checked_shl(u32::try_from(shift).ok()?)?;
        if byte & 0x80 == 0 {
            return Some(value);
        }
    }
    None
}

// Every length-delimited field in this private projection is another
// projection message (there are no bytes/string fields).  Counting the
// emitted wire fields recursively gives an independent census for the
// report constants and catches a future field omission in preflight.
fn wire_field_count(source: &[u8]) -> Option<usize> {
    let mut cursor = 0usize;
    let mut count = 0usize;
    while cursor < source.len() {
        let tag = read_varint(source, &mut cursor)?;
        let wire_type = u8::try_from(tag & 0x07).ok()?;
        count = count.checked_add(1)?;
        match wire_type {
            0 => {
                let _ = read_varint(source, &mut cursor)?;
            },
            1 => cursor = cursor.checked_add(8)?,
            2 => {
                let length = usize::try_from(read_varint(source, &mut cursor)?).ok()?;
                let end = cursor.checked_add(length)?;
                count = count.checked_add(wire_field_count(source.get(cursor..end)?)?)?;
                cursor = end;
            },
            5 => cursor = cursor.checked_add(4)?,
            _ => return None,
        }
        if cursor > source.len() {
            return None;
        }
    }
    Some(count)
}

#[test]
fn movie_projection_matches_native_with_poster() {
    let write = movie_write(Some(31));
    let encoded = encode_media_archive(&write, EncodeOptions::for_write(&write)).unwrap();
    assert_eq!(encoded, native_oracle(&write));
}

#[test]
fn movie_projection_matches_native_without_poster() {
    let write = movie_write(None);
    let encoded = encode_media_archive(&write, EncodeOptions::for_write(&write)).unwrap();
    assert_eq!(encoded, native_oracle(&write));
}

#[test]
fn audio_projection_matches_native() {
    let write = audio_write();
    let encoded = encode_media_archive(&write, EncodeOptions::for_write(&write)).unwrap();
    assert_eq!(encoded, native_oracle(&write));
}

#[test]
fn optional_geometry_scalars_preserve_absent_wire_fields() {
    let write = MediaArchiveWrite::audio(
        11,
        17,
        19,
        23,
        29,
        Geometry::new(Point::new(12.5, -4.25), Size::new(320.0, 180.0), None, None),
        7.5,
    );
    let encoded = encode_media_archive(&write, EncodeOptions::for_write(&write)).unwrap();
    assert_eq!(encoded, native_oracle(&write));
}

#[test]
fn invalid_zero_identifier_is_rejected_before_encoding() {
    let write = MediaArchiveWrite::audio(0, 17, 19, 23, 29, geometry(), 7.5);
    assert!(matches!(
        encode_media_archive(&write, EncodeOptions::for_write(&write)),
        Err(EncodeError::InvalidInput(InvalidInput::ZeroIdentifier(
            "parent_identifier"
        )))
    ));
}

#[test]
fn non_finite_and_negative_geometry_are_rejected() {
    let non_finite = MediaArchiveWrite::audio(
        11,
        17,
        19,
        23,
        29,
        Geometry::new(
            Point::new(f32::NAN, 0.0),
            Size::new(1.0, 1.0),
            Some(0),
            Some(0.0),
        ),
        1.0,
    );
    assert!(matches!(
        encode_media_archive(&non_finite, EncodeOptions::for_write(&non_finite)),
        Err(EncodeError::InvalidInput(InvalidInput::NonFinite(
            "geometry.position.x"
        )))
    ));

    let negative = MediaArchiveWrite::audio(
        11,
        17,
        19,
        23,
        29,
        Geometry::new(
            Point::new(0.0, 0.0),
            Size::new(-1.0, 1.0),
            Some(0),
            Some(0.0),
        ),
        1.0,
    );
    assert!(matches!(
        encode_media_archive(&negative, EncodeOptions::for_write(&negative)),
        Err(EncodeError::InvalidInput(InvalidInput::NegativeSize(
            "geometry.size"
        )))
    ));
}

#[test]
fn maximum_identifier_and_zero_sized_audio_are_supported() {
    let write = MediaArchiveWrite::audio(
        u64::MAX,
        u64::MAX - 1,
        u64::MAX - 2,
        u64::MAX - 3,
        u64::MAX - 4,
        Geometry::new(
            Point::new(0.0, 0.0),
            Size::new(0.0, 0.0),
            Some(0),
            Some(0.0),
        ),
        0.0,
    );
    let encoded = encode_media_archive(&write, EncodeOptions::for_write(&write)).unwrap();
    assert_eq!(encoded, native_oracle(&write));
}

#[test]
fn exact_resource_limits_are_admitted_and_one_below_is_rejected() {
    let write = movie_write(Some(31));
    let output =
        encode_media_archive_with_report(&write, EncodeOptions::for_write(&write)).unwrap();
    let report = output.report();
    assert!(
        encode_media_archive(
            &write,
            EncodeOptions::for_write(&write).with_max_output_bytes(report.output_bytes())
        )
        .is_ok()
    );
    assert!(matches!(
        encode_media_archive(
            &write,
            EncodeOptions::for_write(&write).with_max_output_bytes(report.output_bytes() - 1)
        ),
        Err(EncodeError::Resource(EncodeLimit::OutputBytes { .. }))
    ));
    assert!(
        encode_media_archive(
            &write,
            EncodeOptions::for_write(&write).with_max_references(report.references())
        )
        .is_ok()
    );
    assert!(matches!(
        encode_media_archive(
            &write,
            EncodeOptions::for_write(&write).with_max_references(report.references() - 1)
        ),
        Err(EncodeError::Resource(EncodeLimit::References { .. }))
    ));
    assert!(
        encode_media_archive(
            &write,
            EncodeOptions::for_write(&write).with_max_fields(report.fields())
        )
        .is_ok()
    );
    assert!(matches!(
        encode_media_archive(
            &write,
            EncodeOptions::for_write(&write).with_max_fields(report.fields() - 1)
        ),
        Err(EncodeError::Resource(EncodeLimit::Fields { .. }))
    ));
    assert!(
        encode_media_archive(
            &write,
            EncodeOptions::for_write(&write).with_max_work_bytes(report.work_bytes())
        )
        .is_ok()
    );
    assert!(matches!(
        encode_media_archive(
            &write,
            EncodeOptions::for_write(&write).with_max_work_bytes(report.work_bytes() - 1)
        ),
        Err(EncodeError::Resource(EncodeLimit::WorkBytes { .. }))
    ));
    assert!(
        encode_media_archive(
            &write,
            EncodeOptions::for_write(&write).with_max_allocations(report.allocations())
        )
        .is_ok()
    );
    assert!(matches!(
        encode_media_archive(
            &write,
            EncodeOptions::for_write(&write).with_max_allocations(report.allocations() - 1)
        ),
        Err(EncodeError::Resource(EncodeLimit::Allocations { .. }))
    ));
}

#[test]
fn report_field_census_matches_emitted_wire() {
    for write in [movie_write(Some(31)), movie_write(None), audio_write()] {
        let output =
            encode_media_archive_with_report(&write, EncodeOptions::for_write(&write)).unwrap();
        assert_eq!(
            output.report().fields(),
            wire_field_count(output.bytes()).expect("valid projection wire")
        );
    }
}
