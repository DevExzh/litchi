use super::*;
use buffa::Message as _;
use litchi_iwa_protos::{tsk, tsp};

fn color() -> AuthorColorWrite {
    AuthorColorWrite::new(
        1,
        Some(0.2),
        Some(0.3),
        Some(0.4),
        Some(1.0),
        None,
        None,
        None,
        None,
        None,
        Some(1),
    )
}

fn author() -> AnnotationAuthorWrite<'static> {
    static IDS: [&str; 2] = ["public-a", "public-b"];
    AnnotationAuthorWrite::new(
        Some("Ada"),
        Some(color()),
        Some("public-a"),
        Some(false),
        &IDS,
    )
}

#[test]
fn author_round_trip_preserves_optional_values() {
    let write = author();
    let (bytes, report) =
        encode_annotation_author_with_report(&write, EncodeOptions::for_author(&write)).unwrap();
    assert_eq!(report.allocations(), 3);
    let snapshot = decode_annotation_author(&bytes, DecodeOptions::for_source(&bytes)).unwrap();
    assert_eq!(snapshot.name(), Some("Ada"));
    assert_eq!(snapshot.public_id(), Some("public-a"));
    assert_eq!(snapshot.is_public_author(), Some(false));
    assert_eq!(
        snapshot.public_ids().collect::<Vec<_>>(),
        ["public-a", "public-b"]
    );
    assert_eq!(snapshot.color().unwrap().red(), Some(0.2));
}

#[test]
fn encode_reports_charge_only_materialized_view_allocations() {
    static EMPTY: [&str; 0] = [];
    let empty_author = AnnotationAuthorWrite::new(None, None, None, None, &EMPTY);
    let (empty_author_bytes, empty_author_report) = encode_annotation_author_with_report(
        &empty_author,
        EncodeOptions::for_author(&empty_author),
    )
    .unwrap();
    assert!(empty_author_bytes.is_empty());
    assert_eq!(empty_author_report.allocations(), 0);

    let identifiers = [7, 9];
    let storage = AnnotationAuthorStorageWrite::new(&identifiers);
    let (_, storage_report) = encode_annotation_author_storage_with_report(
        &storage,
        EncodeOptions::for_storage(&storage),
    )
    .unwrap();
    assert_eq!(storage_report.allocations(), 2);

    let empty_storage = AnnotationAuthorStorageWrite::new(&EMPTY_U64);
    let (_, empty_storage_report) = encode_annotation_author_storage_with_report(
        &empty_storage,
        EncodeOptions::for_storage(&empty_storage),
    )
    .unwrap();
    assert_eq!(empty_storage_report.allocations(), 0);
}

#[test]
fn storage_append_remove_preserves_unknown_bytes() {
    let source = [
        0x0a, 0x02, 0x08, 0x07, 0x7a, 0x01, 0x41, 0x0a, 0x02, 0x08, 0x09,
    ];
    let options = DecodeOptions::for_source(&source);
    let appended = rewrite_annotation_author_storage(
        &source,
        AnnotationAuthorStorageRewrite::append(11),
        options,
    )
    .unwrap();
    assert!(appended.starts_with(&source));
    assert_eq!(appended[2..5], source[2..5]);
    let removed = rewrite_annotation_author_storage(
        &appended,
        AnnotationAuthorStorageRewrite::remove(0, 7),
        DecodeOptions::for_source(&appended),
    )
    .unwrap();
    assert_eq!(
        removed,
        [
            0x7a, 0x01, 0x41, 0x0a, 0x02, 0x08, 0x09, 0x0a, 0x02, 0x08, 0x0b,
        ]
    );
}

#[test]
fn duplicate_singular_and_invalid_color_are_rejected() {
    let duplicate = [0x0a, 0x01, b'a', 0x0a, 0x01, b'b'];
    let error = decode_annotation_author(&duplicate, DecodeOptions::for_source(&duplicate))
        .expect_err("duplicate name");
    assert_eq!(
        error.duplicate_singular_field(),
        Some("TSK.AnnotationAuthorArchive.name")
    );

    let nonfinite = [0x12, 0x05, 0x08, 0x01, 0x1d, 0, 0, 0xc0, 0x7f];
    assert!(decode_annotation_author(&nonfinite, DecodeOptions::for_source(&nonfinite)).is_err());
}

#[test]
fn unknown_fields_are_accepted_but_known_wire_and_text_remain_strict() {
    let unknown = [0x7a, 0x01, b'x'];
    let snapshot = decode_annotation_author(&unknown, DecodeOptions::for_source(&unknown)).unwrap();
    assert_eq!(snapshot.name(), None);

    let invalid_utf8 = [0x0a, 0x01, 0xff];
    let error = decode_annotation_author(&invalid_utf8, DecodeOptions::for_source(&invalid_utf8))
        .expect_err("invalid author name UTF-8");
    assert_eq!(
        error.invalid_utf8_field(),
        Some("TSK.AnnotationAuthorArchive.name")
    );

    let bad_wire = [0x08, 0x01];
    assert!(decode_annotation_author(&bad_wire, DecodeOptions::for_source(&bad_wire)).is_err());
}

#[test]
fn buffa_author_view_matches_native_for_every_native_color_model() {
    let colors = [
        tsp::Color {
            model: 1,
            r: Some(0.2),
            g: Some(0.3),
            b: Some(0.4),
            a: Some(1.0),
            rgbspace: Some(1),
            ..Default::default()
        },
        tsp::Color {
            model: 2,
            c: Some(0.1),
            m: Some(0.2),
            y: Some(0.3),
            k: Some(0.4),
            a: Some(0.9),
            ..Default::default()
        },
        tsp::Color {
            model: 3,
            w: Some(0.75),
            a: Some(0.8),
            ..Default::default()
        },
    ];
    for (index, color) in colors.into_iter().enumerate() {
        let author = tsk::AnnotationAuthorArchive {
            name: Some(format!("native-author-{index}")),
            color: Some(color),
            public_id: Some(format!("native-public-{index}")),
            is_public_author: Some(index % 2 == 0),
            public_ids: vec![format!("native-public-{index}"), "shared".to_owned()],
        };
        let source = author.encode_to_vec();
        let native_author =
            tsk::AnnotationAuthorArchive::decode_from_slice(source.as_slice()).unwrap();
        assert_eq!(native_author, author);
        let public_id = author.public_id.as_deref();
        let public_ids = [author.public_ids[0].as_str(), author.public_ids[1].as_str()];
        let write = AnnotationAuthorWrite::new(
            author.name.as_deref(),
            author.color.as_ref().map(|value| {
                AuthorColorWrite::new(
                    value.model,
                    value.r,
                    value.g,
                    value.b,
                    value.a,
                    value.c,
                    value.m,
                    value.y,
                    value.k,
                    value.w,
                    value.rgbspace,
                )
            }),
            public_id,
            author.is_public_author,
            &public_ids,
        );
        let encoded = encode_annotation_author(&write, EncodeOptions::for_author(&write))
            .expect("Buffa author encoding");
        assert_eq!(encoded, source);
        let snapshot =
            decode_annotation_author(&source, DecodeOptions::for_source(&source)).unwrap();
        assert_eq!(snapshot.name(), author.name.as_deref());
        assert_eq!(snapshot.public_id(), author.public_id.as_deref());
        assert_eq!(snapshot.is_public_author(), author.is_public_author);
        assert_eq!(
            snapshot.public_ids().collect::<Vec<_>>(),
            [author.public_ids[0].as_str(), author.public_ids[1].as_str()]
        );
        let actual = snapshot.color().expect("native color");
        assert_eq!(actual.model(), color.model);
        assert_eq!(actual.red(), color.r);
        assert_eq!(actual.green(), color.g);
        assert_eq!(actual.blue(), color.b);
        assert_eq!(actual.alpha(), color.a);
        assert_eq!(actual.cyan(), color.c);
        assert_eq!(actual.magenta(), color.m);
        assert_eq!(actual.yellow(), color.y);
        assert_eq!(actual.black(), color.k);
        assert_eq!(actual.white(), color.w);
        assert_eq!(actual.rgbspace(), color.rgbspace);
    }
}

#[test]
fn decode_and_encode_limits_are_inclusive_at_the_reported_boundary() {
    let write = author();
    let (source, encode_report) =
        encode_annotation_author_with_report(&write, EncodeOptions::for_author(&write)).unwrap();
    let exact_encode = EncodeOptions::new(
        encode_report.output_bytes(),
        encode_report.fields(),
        encode_report.work_bytes(),
        encode_report.references(),
        encode_report.text_bytes(),
        encode_report.allocations(),
    );
    let (encoded_again, _) = encode_annotation_author_with_report(&write, exact_encode).unwrap();
    assert_eq!(encoded_again, source);
    assert!(matches!(
        encode_annotation_author(
            &write,
            exact_encode.with_max_output_bytes(encode_report.output_bytes() - 1),
        ),
        Err(EncodeError {
            kind: EncodeErrorKind::Resource(EncodeLimit::OutputBytes { .. })
        })
    ));

    let (_, decode_report) =
        decode_annotation_author_with_report(&source, DecodeOptions::for_source(&source)).unwrap();
    let exact_decode = DecodeOptions::new(
        source.len(),
        decode_report.fields(),
        decode_report.work_bytes(),
        decode_report.max_depth().max(1),
        decode_report.references(),
        decode_report.text_bytes(),
        decode_report.allocations(),
    );
    decode_annotation_author(&source, exact_decode).unwrap();
    assert!(matches!(
        decode_annotation_author(
            &source,
            exact_decode.with_max_work_bytes(decode_report.work_bytes() - 1),
        ),
        Err(DecodeError {
            kind: DecodeErrorKind::Resource(DecodeLimit::Work { .. })
        })
    ));
    assert!(matches!(
        decode_annotation_author(
            &source,
            exact_decode.with_max_fields(decode_report.fields() - 1),
        ),
        Err(DecodeError {
            kind: DecodeErrorKind::Resource(DecodeLimit::Fields { .. })
        })
    ));
    assert!(matches!(
        decode_annotation_author(
            &source,
            exact_decode.with_max_text_bytes(decode_report.text_bytes() - 1),
        ),
        Err(DecodeError {
            kind: DecodeErrorKind::Resource(DecodeLimit::Text { .. })
        })
    ));
}

#[test]
fn prepared_storage_rewrite_accepts_exact_requirements_only() {
    let source = [0x0a, 0x02, 0x08, 0x07, 0x7a, 0x01, 0x41];
    let options = DecodeOptions::for_source(&source);
    let prepared = prepare_annotation_author_storage_rewrite(
        &source,
        AnnotationAuthorStorageRewrite::append(11),
        options,
    )
    .unwrap();
    let requirements = prepared.requirements();
    assert!(requirements.allocations() > 1);
    let (candidate, report) = prepared.execute(requirements.exact()).unwrap();
    assert_eq!(
        candidate,
        [
            0x0a, 0x02, 0x08, 0x07, 0x7a, 0x01, 0x41, 0x0a, 0x02, 0x08, 0x0b
        ]
    );
    assert_eq!(report.output_bytes(), requirements.output_bytes());

    let prepared = prepare_annotation_author_storage_rewrite(
        &source,
        AnnotationAuthorStorageRewrite::append(11),
        options,
    )
    .unwrap();
    let mut insufficient = prepared.requirements().exact();
    insufficient.output_bytes -= 1;
    assert!(matches!(
        prepared.execute(insufficient),
        Err(DecodeError {
            kind: DecodeErrorKind::Resource(DecodeLimit::OutputBytes { .. })
        })
    ));

    let prepared = prepare_annotation_author_storage_rewrite(
        &source,
        AnnotationAuthorStorageRewrite::append(11),
        options,
    )
    .unwrap();
    let mut insufficient = prepared.requirements().exact();
    insufficient.allocations -= 1;
    assert!(matches!(
        prepared.execute(insufficient),
        Err(DecodeError {
            kind: DecodeErrorKind::Resource(DecodeLimit::Allocations { .. })
        })
    ));

    let removed = prepare_annotation_author_storage_rewrite(
        &source,
        AnnotationAuthorStorageRewrite::remove(0, 7),
        options,
    )
    .unwrap();
    assert_eq!(removed.requirements().references(), 0);
}

const EMPTY_U64: [u64; 0] = [];
