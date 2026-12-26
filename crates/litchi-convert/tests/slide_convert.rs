//! PPT <-> PPTX conversion against the native Office twins: oracle
//! comparison, round trips, output validity and the fidelity report.

#![cfg(feature = "slide")]

mod common;

use common::slide::{DeckSummary, ShapeClass, SlideSummary, summarize};
use litchi_convert::{Category, Error, FileFormat, OnLoss, Options, Severity, convert};

/// Geometry tolerance: an eighth of an inch.
const TOLERANCE: i64 = 914_400 / 8;

/// A difference a converted presentation is allowed to have from its
/// native twin, because the converter or the formats cannot do better.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Allowed {
    /// The text of a slide differs (field values, placeholder prompts).
    SlideText(usize),
    /// The shape classes of a slide differ (flattened groups, frames).
    Shapes(usize),
    /// The geometry of text frames on a slide is not compared.
    Geometry(usize),
    /// The comment count of a slide differs.
    Comments(usize),
    /// The notes of a slide differ.
    Notes(usize),
    /// The transition flag of a slide differs.
    Transition(usize),
}

/// The differences allowed per fixture and direction.
fn allowed(stem: &str, to: FileFormat) -> Vec<Allowed> {
    use Allowed::{Comments, Shapes, SlideText, Transition};
    // Shape classes differ throughout: PPT stores pictures, OLE and media
    // frames, lines and table groups differently from PresentationML, and
    // the PPT builder flattens groups and draws master decorations on each
    // slide. The comparison keeps table counts and text-frame geometry.
    let mut list: Vec<Allowed> = (0..16).map(Shapes).collect();
    match (stem, to) {
        // PowerPoint keeps date and footer text on the PPT master but on
        // each PPTX slide; the PPT builder draws the PPTX master's text box
        // on every slide.
        ("powerpoint-master-motion", _) => list.extend((0..7).map(SlideText)),
        // SmartArt text exists only in the PPTX drawing fallback, which the
        // converter keeps as shapes.
        ("powerpoint-visual-objects", FileFormat::Ppt) => list.push(SlideText(2)),
        _ => {},
    }
    match (stem, to) {
        // Office drops the modern comment when it saves PPT, and the PPT
        // comment becomes a modern one when it saves PPTX; the converter
        // keeps the comment in both directions.
        ("powerpoint-master-motion", _) => list.push(Comments(4)),
        ("powerpoint-navigation-review", _) => list.push(Comments(3)),
        _ => {},
    }
    if to == FileFormat::Ppt {
        // PowerPoint writes an empty slide-show info record with an effect
        // for a hidden slide; the builder writes only the hidden flag.
        match stem {
            "powerpoint-master-motion" => list.push(Transition(3)),
            "powerpoint-navigation-review" => list.push(Transition(2)),
            _ => {},
        }
    }
    list
}

/// Slide-number fields read as `*` from PPT text and as their value from
/// PPTX text; both become `#`.
fn fields(text: &str, slide: usize) -> String {
    let number = (slide + 1).to_string();
    text.split(' ')
        .map(|token| {
            if token == "*" || token == number {
                "#"
            } else {
                token
            }
        })
        .collect::<Vec<_>>()
        .join(" ")
}

fn compare(
    converted: &DeckSummary,
    twin: &DeckSummary,
    allowed: &[Allowed],
    context: &str,
) -> Vec<String> {
    let mut problems = Vec::new();
    if (converted.size.0 - twin.size.0).abs() > TOLERANCE
        || (converted.size.1 - twin.size.1).abs() > TOLERANCE
    {
        problems.push(format!(
            "{context}: slide size {:?} != {:?}",
            converted.size, twin.size
        ));
    }
    if converted.slides.len() != twin.slides.len() {
        problems.push(format!(
            "{context}: {} slides != {}",
            converted.slides.len(),
            twin.slides.len()
        ));
        return problems;
    }
    for (index, (left, right)) in converted.slides.iter().zip(&twin.slides).enumerate() {
        compare_slide(index, left, right, allowed, context, &mut problems);
    }
    problems
}

#[test]
fn authored_multiple_masters_keep_legacy_identity_links() {
    let logo = vec![
        0x89, b'P', b'N', b'G', 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0x00, 0x0d, b'I', b'H', b'D', b'R',
        0, 0, 0, 1, 0, 0, 0, 1, 8, 6, 0, 0, 0, 0x1f, 0x15, 0xc4, 0x89, 0, 0, 0, 0x0d, b'I', b'D',
        b'A', b'T', 0x78, 0x9c, 0x63, 0xf8, 0xcf, 0xc0, 0xf0, 0x1f, 0, 5, 0, 1, 0xff, 0x89, 0x99,
        0x3d, 0x1d, 0, 0, 0, 0, b'I', b'E', b'N', b'D', 0xae, 0x42, 0x60, 0x82,
    ];
    let mut master_a_shape = litchi_pptx::authoring::Shape::new(
        10,
        litchi_pptx::authoring::ShapeKind::Shape { text_box: true },
    );
    master_a_shape.xfrm = Some(litchi_pptx::authoring::Xfrm {
        x: 100_000,
        y: 100_000,
        cx: 1_500_000,
        cy: 300_000,
        ..litchi_pptx::authoring::Xfrm::default()
    });
    master_a_shape.text = Some(litchi_pptx::authoring::TextBody::plain("MASTER A"));
    let mut master_b_shape = master_a_shape.clone();
    master_b_shape.id = 20;
    master_b_shape.text = Some(litchi_pptx::authoring::TextBody::plain("MASTER B"));
    let mut master_a_picture = litchi_pptx::authoring::Shape::new(
        12,
        litchi_pptx::authoring::ShapeKind::Picture {
            image: litchi_pptx::authoring::ImageRef(0),
            crop: litchi_pptx::authoring::Crop::default(),
        },
    );
    master_a_picture.xfrm = Some(litchi_pptx::authoring::Xfrm {
        x: 2_000_000,
        y: 100_000,
        cx: 1_000_000,
        cy: 1_000_000,
        ..litchi_pptx::authoring::Xfrm::default()
    });
    let mut master_b_picture = master_a_picture.clone();
    master_b_picture.id = 22;
    master_b_picture.xfrm.as_mut().unwrap().x = 3_000_000;
    let first = litchi_pptx::authoring::Slide {
        master: 0,
        ..litchi_pptx::authoring::Slide::default()
    };
    let second = litchi_pptx::authoring::Slide {
        master: 1,
        ..litchi_pptx::authoring::Slide::default()
    };
    let deck = litchi_pptx::authoring::Deck {
        width: 9_144_000,
        height: 6_858_000,
        masters: vec![
            litchi_pptx::authoring::Master {
                shapes: vec![master_a_shape, master_a_picture],
                ..litchi_pptx::authoring::Master::default()
            },
            litchi_pptx::authoring::Master {
                shapes: vec![master_b_shape, master_b_picture],
                ..litchi_pptx::authoring::Master::default()
            },
        ],
        slides: vec![first, second],
        images: vec![litchi_pptx::authoring::Image {
            bytes: logo,
            kind: litchi_pptx::authoring::PictureFormat::Png,
        }],
        ..litchi_pptx::authoring::Deck::default()
    };
    let source = litchi_pptx::authoring::write(&deck)
        .expect("author PPTX")
        .to_bytes()
        .expect("PPTX bytes");
    let converted = convert(&source, FileFormat::Ppt, &Options::new()).expect("PPT output");
    assert!(!converted.report.findings().iter().any(|finding| {
        finding.category == Category::MastersLayouts && finding.severity == Severity::Dropped
    }));
    assert!(!converted.report.findings().iter().any(|finding| {
        finding.category == Category::Images && finding.severity == Severity::Dropped
    }));
    let package = litchi_ppt::Package::from_bytes(&converted.output).expect("open PPT");
    let presentation = package.presentation().expect("PPT presentation");
    let structure = presentation.document_structure().expect("PPT structure");
    assert_eq!(structure.masters().len(), 2);
    assert_eq!(structure.slides().len(), 2);
    assert_eq!(
        structure
            .masters()
            .iter()
            .map(|master| master.master_id())
            .collect::<Vec<_>>(),
        vec![0x8000_0000, 0x8000_0001]
    );
    let round_trip =
        convert(&converted.output, FileFormat::Pptx, &Options::new()).expect("PPTX round trip");
    let round_trip_package =
        litchi_pptx::Package::from_bytes(&round_trip.output).expect("open round-trip PPTX");
    let round_trip_deck =
        litchi_pptx::authoring::read(&round_trip_package).expect("read round-trip authoring deck");
    assert!(!round_trip_deck.slides[0].shapes.iter().any(|shape| {
        shape
            .text
            .as_ref()
            .is_some_and(|text| text.text().contains("MASTER A"))
    }));
    assert!(!round_trip_deck.slides[1].shapes.iter().any(|shape| {
        shape
            .text
            .as_ref()
            .is_some_and(|text| text.text().contains("MASTER B"))
    }));
    assert_eq!(round_trip_deck.masters.len(), 2);
    for master in &round_trip_deck.masters {
        assert!(master.shapes.iter().any(|shape| {
            matches!(
                shape.kind,
                litchi_pptx::authoring::ShapeKind::Picture { .. }
            )
        }));
    }
    let master_images: Vec<_> = round_trip_deck
        .images
        .iter()
        .filter(|image| image.bytes.starts_with(b"\x89PNG\r\n\x1a\n"))
        .collect();
    assert_eq!(master_images.len(), 1);
}

#[test]
fn authored_master_decorations_keep_z_order_ids_and_payloads() {
    use litchi_pptx::authoring::{Image, ImageRef, Master, Shape, ShapeKind, Slide, Xfrm};

    let first = common::read(
        &std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/officecli/examples/word/pictures-logo.png"),
    );
    let second = common::read(
        &std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/officecli/examples/word/pictures-banner.png"),
    );
    let text = |id, value, x| {
        let mut shape = Shape::new(id, ShapeKind::Shape { text_box: true });
        shape.xfrm = Some(Xfrm {
            x,
            y: 100_000,
            cx: 1_500_000,
            cy: 300_000,
            ..Xfrm::default()
        });
        shape.text = Some(litchi_pptx::authoring::TextBody::plain(value));
        shape
    };
    let picture = |id, image, x| {
        let mut shape = Shape::new(
            id,
            ShapeKind::Picture {
                image: ImageRef(image),
                crop: litchi_pptx::authoring::Crop::default(),
            },
        );
        shape.xfrm = Some(Xfrm {
            x,
            y: 600_000,
            cx: 900_000,
            cy: 900_000,
            ..Xfrm::default()
        });
        shape
    };
    let deck = litchi_pptx::authoring::Deck {
        width: 9_144_000,
        height: 6_858_000,
        masters: vec![Master {
            shapes: vec![
                text(10, "MASTER FIRST", 100_000),
                picture(11, 0, 2_000_000),
                text(12, "MASTER SECOND", 3_500_000),
                picture(13, 1, 5_000_000),
                picture(14, 0, 6_000_000),
            ],
            ..Master::default()
        }],
        slides: vec![Slide::default()],
        images: vec![
            Image {
                bytes: first.clone(),
                kind: litchi_pptx::authoring::PictureFormat::Png,
            },
            Image {
                bytes: second.clone(),
                kind: litchi_pptx::authoring::PictureFormat::Png,
            },
        ],
        ..litchi_pptx::authoring::Deck::default()
    };
    let source = litchi_pptx::authoring::write(&deck)
        .expect("author PPTX")
        .to_bytes()
        .expect("PPTX bytes");
    let converted = convert(&source, FileFormat::Ppt, &Options::new()).expect("PPT output");
    assert!(!converted.report.findings().iter().any(|finding| {
        finding.category == Category::MastersLayouts && finding.severity == Severity::Dropped
    }));
    assert!(!converted.report.findings().iter().any(|finding| {
        finding.category == Category::Images && finding.severity == Severity::Dropped
    }));
    let package = litchi_ppt::Package::from_bytes(&converted.output).expect("open PPT");
    let presentation = package.presentation().expect("PPT presentation");
    for slide in presentation.slides().expect("PPT slides") {
        slide.shapes().expect("PPT slide shapes");
        assert!(!slide.text().expect("PPT slide text").contains("MASTER"));
    }
    let round_trip =
        convert(&converted.output, FileFormat::Pptx, &Options::new()).expect("PPTX round trip");
    let round_trip_package =
        litchi_pptx::Package::from_bytes(&round_trip.output).expect("open round-trip PPTX");
    let round_trip_deck =
        litchi_pptx::authoring::read(&round_trip_package).expect("read round-trip deck");
    let mut order = Vec::new();
    for shape in &round_trip_deck.masters[0].shapes {
        match &shape.kind {
            ShapeKind::Picture { .. } => order.push("picture"),
            ShapeKind::Shape { .. }
                if shape
                    .text
                    .as_ref()
                    .is_some_and(|text| text.text().contains("MASTER FIRST")) =>
            {
                order.push("first")
            },
            ShapeKind::Shape { .. }
                if shape
                    .text
                    .as_ref()
                    .is_some_and(|text| text.text().contains("MASTER SECOND")) =>
            {
                order.push("second")
            },
            _ => {},
        }
    }
    assert_eq!(order, ["first", "picture", "second", "picture", "picture"]);
    assert!(round_trip_deck.slides[0].shapes.iter().all(|shape| {
        shape
            .text
            .as_ref()
            .is_none_or(|text| !text.text().contains("MASTER"))
    }));
    assert!(
        round_trip_deck
            .images
            .iter()
            .any(|image| image.bytes == first)
    );
    assert!(
        round_trip_deck
            .images
            .iter()
            .any(|image| image.bytes == second)
    );
    assert_eq!(round_trip_deck.images.len(), 2);
}

fn bmp_twenty_by_ten() -> Vec<u8> {
    let row_bytes = 20 * 3;
    let stride = (row_bytes + 3) & !3;
    let image_size = stride * 10;
    let file_size = 14 + 40 + image_size;
    let mut bytes = Vec::with_capacity(file_size);
    bytes.extend_from_slice(b"BM");
    bytes.extend_from_slice(&(file_size as u32).to_le_bytes());
    bytes.extend_from_slice(&[0; 4]);
    bytes.extend_from_slice(&(54u32).to_le_bytes());
    bytes.extend_from_slice(&(40u32).to_le_bytes());
    bytes.extend_from_slice(&(20i32).to_le_bytes());
    bytes.extend_from_slice(&(10i32).to_le_bytes());
    bytes.extend_from_slice(&(1u16).to_le_bytes());
    bytes.extend_from_slice(&(24u16).to_le_bytes());
    bytes.extend_from_slice(&[0; 4]);
    bytes.extend_from_slice(&(image_size as u32).to_le_bytes());
    bytes.extend_from_slice(&(2835i32).to_le_bytes());
    bytes.extend_from_slice(&(2835i32).to_le_bytes());
    bytes.extend_from_slice(&[0; 8]);
    bytes.extend(std::iter::repeat_n(0x55, image_size));
    bytes
}

#[test]
fn bmp_master_picture_uses_one_validated_dib_for_master_and_slide() {
    use litchi_pptx::authoring::{Image, ImageRef, Master, Shape, ShapeKind, Slide, Xfrm};

    let mut master_picture = Shape::new(
        10,
        ShapeKind::Picture {
            image: ImageRef(0),
            crop: litchi_pptx::authoring::Crop::default(),
        },
    );
    master_picture.xfrm = Some(Xfrm {
        x: 500_000,
        y: 500_000,
        cx: 1_828_800,
        cy: 914_400,
        ..Xfrm::default()
    });
    let mut slide_picture = master_picture.clone();
    slide_picture.id = 20;
    slide_picture.xfrm.as_mut().unwrap().x = 3_000_000;
    let deck = litchi_pptx::authoring::Deck {
        width: 9_144_000,
        height: 6_858_000,
        masters: vec![Master {
            shapes: vec![master_picture],
            ..Master::default()
        }],
        slides: vec![Slide::new(vec![slide_picture])],
        images: vec![Image {
            bytes: bmp_twenty_by_ten(),
            kind: litchi_pptx::authoring::PictureFormat::Bmp,
        }],
        ..litchi_pptx::authoring::Deck::default()
    };
    let source = litchi_pptx::authoring::write(&deck)
        .expect("author PPTX")
        .to_bytes()
        .expect("PPTX bytes");
    let converted = convert(&source, FileFormat::Ppt, &Options::new()).expect("PPT output");
    assert!(
        !converted
            .report
            .findings_in(Category::Images)
            .any(|finding| { finding.severity == Severity::Dropped })
    );
    let back =
        convert(&converted.output, FileFormat::Pptx, &Options::new()).expect("PPTX round trip");
    let package = litchi_pptx::Package::from_bytes(&back.output).expect("open PPTX");
    let round_trip = litchi_pptx::authoring::read(&package).expect("read PPTX");
    assert_eq!(round_trip.images.len(), 1);
    assert_eq!(
        round_trip.masters[0]
            .shapes
            .iter()
            .filter(|shape| matches!(shape.kind, ShapeKind::Picture { .. }))
            .count(),
        1
    );
    assert_eq!(
        round_trip.slides[0]
            .shapes
            .iter()
            .filter(|shape| matches!(shape.kind, ShapeKind::Picture { .. }))
            .count(),
        1
    );

    let mut invalid = deck;
    invalid.images[0].bytes = b"BM".to_vec();
    let invalid_source = litchi_pptx::authoring::write(&invalid)
        .expect("author invalid BMP PPTX")
        .to_bytes()
        .expect("invalid BMP PPTX bytes");
    let invalid_converted =
        convert(&invalid_source, FileFormat::Ppt, &Options::new()).expect("invalid BMP output");
    assert!(
        invalid_converted
            .report
            .findings_in(Category::Images)
            .any(|finding| finding.severity == Severity::Dropped)
    );
}

#[test]
fn animations_follow_shapes_that_are_emitted() {
    use litchi_pptx::animations::{Effect, EffectInstance, Sequence};
    use litchi_pptx::authoring::{Shape, ShapeKind, Slide, TextBody, Xfrm};

    let omitted = Shape::new(
        10,
        ShapeKind::Opaque {
            what: litchi_pptx::authoring::Opaque::Chart,
            fallback: None,
            payload: None,
        },
    );
    let mut visible = Shape::new(20, ShapeKind::Shape { text_box: true });
    visible.xfrm = Some(Xfrm {
        x: 500_000,
        y: 500_000,
        cx: 2_000_000,
        cy: 500_000,
        ..Xfrm::default()
    });
    visible.text = Some(TextBody::plain("animated"));
    let mut timing = Sequence::new();
    timing.add(EffectInstance::new(20, Effect::Fade));
    let deck = litchi_pptx::authoring::Deck {
        width: 9_144_000,
        height: 6_858_000,
        slides: vec![Slide {
            shapes: vec![omitted, visible],
            timing: Some(timing),
            ..Slide::default()
        }],
        ..litchi_pptx::authoring::Deck::default()
    };
    let source = litchi_pptx::authoring::write(&deck)
        .expect("author PPTX")
        .to_bytes()
        .expect("PPTX bytes");
    let converted = convert(&source, FileFormat::Ppt, &Options::new()).expect("PPT output");
    assert!(converted.report.converted(Category::Animations) >= 1);
    let package = litchi_ppt::Package::from_bytes(&converted.output).expect("open PPT");
    let presentation = package.presentation().expect("PPT presentation");
    let slides = presentation.slides().expect("PPT slides");
    assert_eq!(slides.len(), 1);
    assert_eq!(slides[0].shapes().expect("PPT shapes").len(), 1);
    let animations = slides[0].animations().expect("PPT animations");
    assert_eq!(animations.len(), 1);
    assert!(animations[0].shape_id > 0);
}

#[test]
fn authored_audio_media_keeps_payload_through_legacy_ppt() {
    let mut audio = litchi_pptx::authoring::Shape::new(
        11,
        litchi_pptx::authoring::ShapeKind::Opaque {
            what: litchi_pptx::authoring::Opaque::Media,
            fallback: None,
            payload: Some(litchi_pptx::authoring::OpaquePayload {
                content_type: "audio/wav".into(),
                bytes: vec![
                    b'R', b'I', b'F', b'F', 36, 0, 0, 0, b'W', b'A', b'V', b'E', b'f', b'm', b't',
                    b' ', 16, 0, 0, 0, 1, 0, 1, 0, 0x40, 0x1f, 0, 0, 0x80, 0x3e, 0, 0, 2, 0, 16, 0,
                    b'd', b'a', b't', b'a', 0, 0, 0, 0,
                ],
                media_kind: Some(litchi_pptx::authoring::MediaKind::Audio),
                target: Some("/ppt/media/input.wav".into()),
            }),
        },
    );
    audio.xfrm = Some(litchi_pptx::authoring::Xfrm {
        x: 914_400,
        y: 914_400,
        cx: 1_828_800,
        cy: 914_400,
        ..litchi_pptx::authoring::Xfrm::default()
    });
    let deck = litchi_pptx::authoring::Deck {
        width: 9_144_000,
        height: 6_858_000,
        slides: vec![litchi_pptx::authoring::Slide::new(vec![audio])],
        ..litchi_pptx::authoring::Deck::default()
    };
    let source = litchi_pptx::authoring::write(&deck)
        .expect("author PPTX")
        .to_bytes()
        .expect("PPTX bytes");
    let converted = convert(&source, FileFormat::Ppt, &Options::new()).expect("PPT output");
    assert_eq!(embedded_waves(&converted.output), 1);
}

#[test]
fn wave_audio_that_powerpoint_saved_reaches_legacy_ppt() {
    // PowerPoint declares WAV parts as `audio/x-wav`.
    let source = fixture("powerpoint-media-objects.pptx");
    let converted = convert_ok(&source, FileFormat::Ppt, "wave-audio");
    assert_eq!(embedded_waves(&converted.output), 1);
}

/// Embedded WAV objects of a PPT that name a sound.
fn embedded_waves(ppt: &[u8]) -> usize {
    litchi_ppt::Package::from_bytes(ppt)
        .expect("open PPT")
        .presentation()
        .expect("presentation")
        .external_media()
        .expect("media")
        .expect("media collection")
        .objects
        .iter()
        .filter(|object| {
            matches!(object, litchi_ppt::external_media::Object::EmbeddedWav(value)
                if value.sound_id.is_some())
        })
        .count()
}

fn compare_slide(
    index: usize,
    left: &SlideSummary,
    right: &SlideSummary,
    allowed: &[Allowed],
    context: &str,
    problems: &mut Vec<String>,
) {
    let ok = |what: Allowed| allowed.contains(&what);
    if fields(&left.text, index) != fields(&right.text, index) && !ok(Allowed::SlideText(index)) {
        problems.push(format!(
            "{context} slide {index}: text {:?} != {:?}",
            left.text, right.text
        ));
    }
    if left.notes != right.notes && !ok(Allowed::Notes(index)) {
        problems.push(format!(
            "{context} slide {index}: notes {:?} != {:?}",
            left.notes, right.notes
        ));
    }
    if left.hidden != right.hidden {
        problems.push(format!(
            "{context} slide {index}: hidden {} != {}",
            left.hidden, right.hidden
        ));
    }
    if left.comments != right.comments && !ok(Allowed::Comments(index)) {
        problems.push(format!(
            "{context} slide {index}: {} comments != {}",
            left.comments, right.comments
        ));
    }
    if left.transition && right.transition && left.effect != right.effect {
        problems.push(format!(
            "{context} slide {index}: effect {:?} != {:?}",
            left.effect, right.effect
        ));
    }
    if left.transition != right.transition && !ok(Allowed::Transition(index)) {
        problems.push(format!(
            "{context} slide {index}: transition {} != {}",
            left.transition, right.transition
        ));
    }
    if !ok(Allowed::Shapes(index)) {
        let mut a = left.shapes.clone();
        let mut b = right.shapes.clone();
        a.sort();
        b.sort();
        if a != b {
            problems.push(format!("{context} slide {index}: shapes {a:?} != {b:?}"));
        }
    }
    if left.count(ShapeClass::Table) != right.count(ShapeClass::Table) {
        problems.push(format!(
            "{context} slide {index}: tables {} != {}",
            left.count(ShapeClass::Table),
            right.count(ShapeClass::Table)
        ));
    }
    if !ok(Allowed::Geometry(index)) {
        geometry(index, left, right, context, problems);
    }
}

/// Text frames present on both sides, matched by text, sit within the
/// tolerance of each other.
fn geometry(
    index: usize,
    left: &SlideSummary,
    right: &SlideSummary,
    context: &str,
    problems: &mut Vec<String>,
) {
    for frame in &left.text_frames {
        if let Some(other) = right.text_frames.iter().find(|other| other.0 == frame.0) {
            let close = (frame.1 - other.1).abs() <= TOLERANCE
                && (frame.2 - other.2).abs() <= TOLERANCE
                && (frame.3 - other.3).abs() <= TOLERANCE
                && (frame.4 - other.4).abs() <= TOLERANCE;
            if !close {
                problems.push(format!(
                    "{context} slide {index}: frame {:?} at {:?} != {:?}",
                    frame.0,
                    (frame.1, frame.2, frame.3, frame.4),
                    (other.1, other.2, other.3, other.4)
                ));
            }
        }
    }
}

fn convert_ok(bytes: &[u8], to: FileFormat, context: &str) -> litchi_convert::Converted<Vec<u8>> {
    convert(bytes, to, &Options::new()).unwrap_or_else(|error| panic!("{context}: {error:?}"))
}

fn oracle(from: FileFormat, to: FileFormat) {
    let pairs = common::pairs(from, to);
    assert!(
        pairs.len() >= 7,
        "{from:?} -> {to:?}: {} pairs",
        pairs.len()
    );
    let mut problems = Vec::new();
    for pair in pairs {
        let converted = convert_ok(&pair.source_bytes(), to, &pair.stem);
        let left = summarize(&converted.output, to);
        let right = summarize(&pair.twin_bytes(), to);
        problems.extend(compare(&left, &right, &allowed(&pair.stem, to), &pair.stem));
        // Text both formats hold survives in every slide.
        let source = summarize(&pair.source_bytes(), from);
        for (index, (converted_slide, source_slide)) in
            left.slides.iter().zip(&source.slides).enumerate()
        {
            for word in source_slide
                .text
                .split(' ')
                .filter(|word| word.len() > 3 && *word != "*")
            {
                if !converted_slide.text.contains(word) {
                    problems.push(format!("{}: slide {index} lost {word:?}", pair.stem));
                }
            }
            if converted_slide.notes != source_slide.notes {
                problems.push(format!(
                    "{}: slide {index} notes {:?} != {:?}",
                    pair.stem, converted_slide.notes, source_slide.notes
                ));
            }
        }
    }
    assert!(
        problems.is_empty(),
        "{} problem(s):\n{}",
        problems.len(),
        problems.join("\n")
    );
}

#[test]
fn ppt_to_pptx_matches_the_native_twins() {
    oracle(FileFormat::Ppt, FileFormat::Pptx);
}

#[test]
fn pptx_to_ppt_matches_the_native_twins() {
    oracle(FileFormat::Pptx, FileFormat::Ppt);
}

/// Fixtures whose round trip adds text: master decorations drawn on each
/// slide, and SmartArt kept as its drawing.
const ROUND_TRIP_ADDS_TEXT: [&str; 2] = ["powerpoint-master-motion", "powerpoint-visual-objects"];

fn round_trip(from: FileFormat, to: FileFormat) {
    let mut problems = Vec::new();
    for pair in common::pairs(from, to) {
        let source = pair.source_bytes();
        let there = convert_ok(&source, to, &pair.stem);
        let back = convert_ok(&there.output, from, &pair.stem);
        let original = summarize(&source, from);
        let returned = summarize(&back.output, from);
        if original.slides.len() != returned.slides.len() {
            problems.push(format!(
                "{}: slide count {} != {}",
                pair.stem,
                returned.slides.len(),
                original.slides.len()
            ));
            continue;
        }
        for (index, (a, b)) in returned.slides.iter().zip(&original.slides).enumerate() {
            // Flattened master decorations and SmartArt drawings add text
            // around the original.
            let (a_text, b_text) = (fields(&a.text, index), fields(&b.text, index));
            let superset =
                ROUND_TRIP_ADDS_TEXT.contains(&pair.stem.as_str()) && a_text.contains(&b_text);
            if a_text != b_text && !superset {
                problems.push(format!(
                    "{} slide {index}: text {:?} != {:?}",
                    pair.stem, a.text, b.text
                ));
            }
            if a.notes != b.notes {
                problems.push(format!("{} slide {index}: notes", pair.stem));
            }
            if a.hidden != b.hidden || a.comments != b.comments {
                problems.push(format!("{} slide {index}: hidden/comments", pair.stem));
            }
            if from == FileFormat::Ppt {
                geometry(index, a, b, &pair.stem, &mut problems);
            }
        }
    }
    assert!(
        problems.is_empty(),
        "{} problem(s):\n{}",
        problems.len(),
        problems.join("\n")
    );
}

#[test]
fn ppt_round_trips_through_pptx() {
    round_trip(FileFormat::Ppt, FileFormat::Pptx);
}

#[test]
fn pptx_round_trips_through_ppt() {
    round_trip(FileFormat::Pptx, FileFormat::Ppt);
}

#[test]
fn outputs_reopen_without_tolerated_defects() {
    for pair in common::pairs(FileFormat::Ppt, FileFormat::Pptx) {
        let pptx = convert_ok(&pair.source_bytes(), FileFormat::Pptx, &pair.stem).output;
        let package = litchi_pptx::Package::from_bytes(&pptx).expect("PPTX reopens");
        assert!(
            package.tolerance_report().is_clean(),
            "{}: {:?}",
            pair.stem,
            package.tolerance_report()
        );
        package
            .validate_master_layout_graph()
            .unwrap_or_else(|error| panic!("{}: {error}", pair.stem));
        let presentation = package.presentation().unwrap();
        for slide in presentation.slides().unwrap() {
            slide.shapes().unwrap();
        }
    }
    for pair in common::pairs(FileFormat::Pptx, FileFormat::Ppt) {
        let ppt = convert_ok(&pair.source_bytes(), FileFormat::Ppt, &pair.stem).output;
        let package = litchi_ppt::Package::from_bytes(&ppt).expect("PPT reopens");
        let presentation = package.presentation().unwrap();
        let report = presentation.collect_tolerance_report().unwrap();
        assert!(report.is_clean(), "{}: {report:?}", pair.stem);
    }
}

fn fixture(name: &str) -> Vec<u8> {
    common::read(&common::corpus_root().join("powerpoint").join(name))
}

#[test]
fn lossy_inputs_report_findings_and_fail_refuses_them() {
    // A Graph chart keeps the series, with Graph defaults for visual styling.
    let pptx = fixture("powerpoint-visual-objects.pptx");
    let converted = convert_ok(&pptx, FileFormat::Ppt, "visual-objects");
    let report = &converted.report;
    assert!(
        report
            .findings_in(Category::Charts)
            .any(|finding| finding.severity == Severity::Degraded),
        "{report:?}"
    );
    assert!(
        report.findings_in(Category::Diagrams).next().is_some(),
        "{report:?}"
    );
    assert!(report.converted(Category::Shapes) > 0);
    let refused = convert(
        &pptx,
        FileFormat::Ppt,
        &Options::new().on_loss(OnLoss::Fail),
    );
    assert!(
        matches!(refused, Err(Error::LossRefused { .. })),
        "{refused:?}"
    );

    // The Excel frame contains a root-only compound file and a preview.
    let ppt = fixture("powerpoint-media-objects.ppt");
    let converted = convert_ok(&ppt, FileFormat::Pptx, "media-objects");
    assert!(
        converted
            .report
            .findings_in(Category::Media)
            .next()
            .is_some()
    );
    assert_eq!(converted.report.converted(Category::EmbeddedObjects), 0);
    assert!(
        converted
            .report
            .findings_in(Category::EmbeddedObjects)
            .any(|finding| finding.reason == litchi_convert::Reason::ReplacedByPicture)
    );
    let package = litchi_pptx::Package::from_bytes(&converted.output).unwrap();
    let deck = litchi_pptx::authoring::read(&package).unwrap();
    assert!(deck.slides[3].shapes.iter().any(|shape| {
        shape.name.as_deref() == Some("Content Placeholder 3")
            && matches!(shape.kind, litchi_pptx::authoring::ShapeKind::Picture { image, .. }
                if !deck.images[image.0].bytes.is_empty())
    }));
    let opc = package.opc().unwrap();
    assert!(!opc.try_iter_parts().any(|part| {
        part.unwrap()
            .partname()
            .as_str()
            .starts_with("/ppt/embeddings/oleObject")
    }));
    assert!(matches!(
        convert(
            &ppt,
            FileFormat::Pptx,
            &Options::new().on_loss(OnLoss::Fail)
        ),
        Err(Error::LossRefused { .. })
    ));

    // Modern comment threads become legacy comments.
    let pptx = fixture("powerpoint-navigation-review.pptx");
    let converted = convert_ok(&pptx, FileFormat::Ppt, "navigation-review");
    assert!(
        converted
            .report
            .findings_in(Category::Comments)
            .next()
            .is_some()
    );
    assert!(converted.report.converted(Category::SpeakerNotes) > 0);

    // Animations are reported, not silently dropped.
    let pptx = fixture("powerpoint-media-objects.pptx");
    let converted = convert_ok(&pptx, FileFormat::Ppt, "media-objects");
    assert!(
        converted
            .report
            .findings_in(Category::Animations)
            .next()
            .is_some()
    );
}

#[test]
fn macros_are_reported() {
    let ppt = fixture("powerpoint-passive-macro.ppt");
    let converted = convert_ok(&ppt, FileFormat::Pptx, "passive-macro");
    assert!(
        converted
            .report
            .findings_in(Category::Macros)
            .any(|finding| finding.severity == Severity::Dropped),
        "{:?}",
        converted.report
    );
}

#[test]
fn authored_pptx_converts_losslessly_in_text() {
    let mut builder = litchi_pptx::builder::Builder::new().unwrap();
    let presentation = builder.presentation().unwrap();
    let slide = presentation.add_slide().unwrap();
    slide.add_text_box("Hello from PPTX", 914_400, 914_400, 3_657_600, 914_400);
    slide.add_rectangle(
        914_400,
        2_743_200,
        1_828_800,
        914_400,
        Some("FF0000".to_owned()),
    );
    slide.set_notes("Speaker words");
    let long_text = "Long text survives the legacy writer. ".repeat(40);
    slide.add_text_box(&long_text, 0, 4_000_000, 8_000_000, 300_000);
    presentation
        .add_slide()
        .unwrap()
        .add_text_box("Second", 0, 0, 1_828_800, 457_200);
    let mut bytes = Vec::new();
    builder.build().unwrap().write_to(&mut bytes).unwrap();
    let ppt = convert_ok(&bytes, FileFormat::Ppt, "authored").output;
    let summary = summarize(&ppt, FileFormat::Ppt);
    assert_eq!(summary.slides.len(), 2);
    assert!(summary.slides[0].text.contains("Hello from PPTX"));
    assert!(
        summary.slides[0]
            .text
            .contains("Long text survives the legacy writer.")
    );
    assert_eq!(summary.slides[0].notes, "Speaker words");
    assert!(summary.slides[0].count(ShapeClass::Shape) >= 2);
    let frame = &summary.slides[0].text_frames[0];
    assert!(
        (frame.1 - 914_400).abs() <= TOLERANCE && (frame.3 - 3_657_600).abs() <= TOLERANCE,
        "{frame:?}"
    );
    let back = convert_ok(&ppt, FileFormat::Pptx, "authored back").output;
    let summary = summarize(&back, FileFormat::Pptx);
    assert_eq!(summary.slides[1].text, "Second");
}

#[test]
fn picture_and_long_text_shapes_survive_pptx_to_ppt() {
    let converted = convert_ok(
        &fixture("powerpoint-visual-objects.pptx"),
        FileFormat::Ppt,
        "visual objects",
    );
    let summary = summarize(&converted.output, FileFormat::Ppt);
    assert_eq!(summary.slides[1].count(ShapeClass::Picture), 1);
    assert!(summary.slides[1].text.contains("EMBEDDED_PICTURE_002"));
}

#[test]
fn garbage_and_truncated_inputs_fail_cleanly() {
    let ppt = fixture("powerpoint-text-table.ppt");
    for cut in [ppt.len() / 2, ppt.len() - 7] {
        let _ = convert(&ppt[..cut], FileFormat::Pptx, &Options::new());
    }
    let pptx = fixture("powerpoint-text-table.pptx");
    for cut in [pptx.len() / 2, pptx.len() - 7] {
        let _ = convert(&pptx[..cut], FileFormat::Ppt, &Options::new());
    }
}

#[test]
fn text_hyperlinks_survive_pptx_to_ppt_and_back() {
    fn links(bytes: &[u8]) -> usize {
        let package = litchi_pptx::Package::from_bytes(bytes).unwrap();
        let deck = litchi_pptx::authoring::read(&package).unwrap();
        deck.slides
            .iter()
            .flat_map(|slide| &slide.shapes)
            .filter_map(|shape| shape.text.as_ref())
            .flat_map(|text| &text.paragraphs)
            .flat_map(|paragraph| &paragraph.runs)
            .filter(|run| run.props.link.is_some())
            .count()
    }
    let pptx = fixture("powerpoint-navigation-review.pptx");
    let original = links(&pptx);
    assert!(original > 0);
    let ppt = convert_ok(&pptx, FileFormat::Ppt, "navigation-review").output;
    let back = convert_ok(&ppt, FileFormat::Pptx, "navigation-review back").output;
    assert_eq!(links(&back), original);
}

fn powerpoint95_fixture(name: &str) -> Vec<u8> {
    common::read(
        &std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/govdocs1/ppt")
            .join(name),
    )
}

/// `PowerPoint` 95 presentations, then `PowerPoint` 4.0 ones saved on
/// Windows and on the Macintosh, which the same reader reads.
#[test]
fn powerpoint95_text_reaches_pptx_slide_by_slide() {
    for name in [
        "405073.ppt",
        "435894.ppt",
        "312138.ppt",
        "549571.ppt",
        "666436.ppt",
        "164517.ppt",
        "922301.ppt",
    ] {
        let bytes = powerpoint95_fixture(name);
        let source = litchi_ppt::powerpoint95::Presentation::from_bytes(&bytes).unwrap();
        let converted = convert_ok(&bytes, FileFormat::Pptx, name);
        let editable =
            litchi_convert::slide::powerpoint95_to_pptx(&source, &Options::new()).unwrap();
        // Only the relationship members may use fast Deflate. Check the
        // size against the ordinary writer on the same formatted content.
        let ordinary = editable.output.to_bytes().unwrap();
        assert!(
            converted.output.len() * 100 <= ordinary.len() * 105,
            "{name}"
        );
        let package = litchi_pptx::Package::from_bytes(&converted.output).unwrap();
        let authored = editable.output.opc().unwrap();
        let exported = package.opc().unwrap();
        assert_eq!(authored.part_count(), exported.part_count());
        assert_eq!(authored.rels().to_xml(), exported.rels().to_xml());
        for part in authored.try_iter_parts() {
            let part = part.unwrap();
            let other = exported.get_part(part.partname()).unwrap();
            assert!(part.blob() == other.blob(), "{name} {}", part.partname());
            assert_eq!(part.rels().to_xml(), other.rels().to_xml());
            assert_eq!(part.content_type(), other.content_type());
        }
        assert_eq!(
            converted.report.findings(),
            editable.report.findings(),
            "{name}"
        );
        let summary = summarize(&converted.output, FileFormat::Pptx);
        assert_eq!(summary.slides.len(), source.slide_count(), "{name}");
        for (slide, converted_slide) in source.slides().iter().zip(&summary.slides) {
            // The fast slide projection inserts separators at run boundaries.
            // Compare the actual text of each frame, including punctuation
            // adjacent to a style change.
            assert_eq!(
                slide
                    .texts()
                    .iter()
                    .map(|t| common::normalize(t.text()))
                    .filter(|s| !s.is_empty())
                    .collect::<Vec<_>>(),
                converted_slide
                    .text_frames
                    .iter()
                    .map(|frame| frame.0.clone())
                    .collect::<Vec<_>>(),
                "{name} slide {}",
                slide.number()
            );
            assert_eq!(
                common::normalize(&slide.notes_text().unwrap_or_default()),
                converted_slide.notes,
                "{name} slide {}",
                slide.number()
            );
            for (_, x, y, width, height) in &converted_slide.text_frames {
                assert!(
                    *x >= 0
                        && *y >= 0
                        && x + width <= summary.size.0
                        && y + height <= summary.size.1,
                    "{name} slide {}: frame {x} {y} {width} {height} off the page {:?}",
                    slide.number(),
                    summary.size
                );
            }
        }
        let report = &converted.report;
        for category in [Category::CharacterFormatting, Category::MastersLayouts] {
            assert!(
                report.findings_in(category).next().is_some(),
                "{name}: {report:?}"
            );
        }
        assert!(report.converted(Category::Text) > 0, "{name}");
        let refused = convert(
            &bytes,
            FileFormat::Pptx,
            &Options::new().on_loss(OnLoss::Fail),
        );
        assert!(matches!(refused, Err(Error::LossRefused { .. })), "{name}");
    }
    let notes = convert_ok(
        &powerpoint95_fixture("666436.ppt"),
        FileFormat::Pptx,
        "notes",
    );
    assert!(notes.report.converted(Category::SpeakerNotes) > 0);
    let objects = convert_ok(
        &powerpoint95_fixture("549571.ppt"),
        FileFormat::Pptx,
        "objects",
    );
    assert!(
        objects
            .report
            .findings_in(Category::EmbeddedObjects)
            .next()
            .is_some()
    );
}

#[test]
fn native_master_drawings_animation_builds_tables_charts_and_backgrounds_reopen() {
    let input = include_bytes!("../../../test-data/ooxml/pptx/legacy-conversion/results.pptx");
    let converted = convert(input, FileFormat::Ppt, &Options::new()).expect("convert presentation");
    let package = litchi_ppt::Package::from_bytes(&converted.output).unwrap();
    let presentation = package.presentation().unwrap();
    let masters = presentation.masters().unwrap();
    assert!(masters.main().len() >= 2);
    assert_eq!(masters.title().len(), 1);
    let title_atom = masters.title()[0]
        .record()
        .find_child(litchi_ppt::RecordType::SlideAtom)
        .unwrap();
    assert_eq!(&title_atom.data[4..12], &[3, 4, 7, 9, 8, 0, 0, 0]);
    assert_eq!(presentation.charts().unwrap().len(), 1);
    let slides = presentation.slides().unwrap();
    let slide = &slides[0];
    assert!(slide.shapes().unwrap().iter().any(|shape| {
        shape
            .as_table()
            .is_some_and(|t| t.cell(0, 0) == Some("North"))
    }));
    assert!(
        slide
            .animation_extension()
            .unwrap()
            .unwrap()
            .animation_hash
            .is_some_and(|hash| hash != 0)
    );
    let tree = slide
        .animation_extension()
        .unwrap()
        .unwrap()
        .time_node
        .as_ref()
        .unwrap();
    assert_eq!(tree.children[0].children.len(), 3);
    assert!(converted.report.converted(Category::Backgrounds) > 0);
}

#[test]
fn table_cell_nonbreaking_spaces_survive_rich_text_conversion() {
    use litchi_pptx::authoring::{Cell, Deck, Shape, ShapeKind, Slide, Table, TextBody, Xfrm};
    let text = "1\u{a0}000";
    let cell = Cell {
        text: TextBody::plain(text),
        grid_span: 1,
        row_span: 1,
        ..Cell::default()
    };
    let mut shape = Shape::new(
        2,
        ShapeKind::Table(Table {
            columns: vec![914400],
            rows: vec![(457200, vec![cell])],
        }),
    );
    shape.xfrm = Some(Xfrm {
        cx: 914400,
        cy: 457200,
        ..Xfrm::default()
    });
    let source = litchi_pptx::authoring::write(&Deck {
        slides: vec![Slide::new(vec![shape])],
        ..Deck::default()
    })
    .unwrap();
    let converted = litchi_convert::slide::pptx_to_ppt(&source, &Options::new()).unwrap();
    let presentation = converted.output.presentation().unwrap();
    let slide = presentation.slide_at(0).unwrap().unwrap();
    assert_eq!(
        slide.shapes().unwrap()[0].as_table().unwrap().cell(0, 0),
        Some(text)
    );
}

#[test]
fn only_layouts_referenced_by_slides_get_additional_ppt_masters() {
    let bytes = include_bytes!("../../../test-data/ooxml/pptx/legacy-conversion/results.pptx");
    let source = litchi_pptx::Package::from_bytes(bytes).unwrap();
    let mut deck = litchi_pptx::authoring::read(&source).unwrap();
    let unused = deck.masters[0].layouts[0].clone();
    deck.masters[0].layouts.insert(0, unused);
    deck.slides[0].layout = Some(1);
    let source = litchi_pptx::authoring::write(&deck).unwrap();
    let full = litchi_pptx::authoring::read(&source).unwrap();
    let selected = litchi_pptx::authoring::read_slide_content(&source).unwrap();
    assert!(!full.masters[0].layouts[0].shapes.is_empty());
    assert!(selected.masters[0].layouts[0].shapes.is_empty());
    assert!(!selected.masters[0].layouts[1].shapes.is_empty());
    assert_eq!(selected.slides[0].layout, Some(1));
    let converted = litchi_convert::slide::pptx_to_ppt(&source, &Options::new()).unwrap();
    let presentation = converted.output.presentation().unwrap();
    let masters = presentation.masters().unwrap();
    assert_eq!(masters.main().len(), 3);
    assert_eq!(masters.title().len(), 1);
}

#[test]
fn modern_and_legacy_comments_convert_in_a_stable_order() {
    let input =
        include_bytes!("../../../test-data/unified-ops/acceptance-fixtures/modern-comments.pptx");
    let convert_once = || {
        convert(input, FileFormat::Ppt, &Options::new())
            .unwrap()
            .output
    };
    let expected = convert_once();
    for run in 2..=20 {
        assert!(convert_once() == expected, "PPT bytes changed on run {run}");
    }
}

#[cfg(feature = "odp")]
#[test]
fn legacy_text_and_notes_reopen_in_impress() {
    for name in [
        "405073.ppt",
        "435894.ppt",
        "549571.ppt",
        "666436.ppt",
        "922301.ppt",
    ] {
        let bytes = powerpoint95_fixture(name);
        let source = litchi_ppt::powerpoint95::Presentation::from_bytes(&bytes).unwrap();
        let converted = convert_ok(&bytes, FileFormat::Odp, name);
        let reopened = litchi_odp::Package::from_bytes(&converted.output).unwrap();
        let slides = reopened.slides().unwrap();
        assert_eq!(slides.len(), source.slide_count());
        for (before, after) in source.slides().iter().zip(slides) {
            assert_eq!(
                common::normalize(&before.text()),
                common::normalize(&after.all_text()),
                "{name} slide {}",
                before.number()
            );
            assert_eq!(
                common::normalize(&before.notes_text().unwrap_or_default()),
                common::normalize(after.notes.as_deref().unwrap_or_default()),
                "{name} notes {}",
                before.number()
            );
        }
        assert!(matches!(
            convert(
                &bytes,
                FileFormat::Odp,
                &Options::new().on_loss(OnLoss::Fail)
            ),
            Err(Error::LossRefused { .. })
        ));
    }
}

#[test]
fn legacy_fonts_and_sizes_survive_pptx_publication() {
    let converted = convert_ok(
        &powerpoint95_fixture("435894.ppt"),
        FileFormat::Pptx,
        "PowerPoint 4.0",
    );
    let pptx = litchi_pptx::Package::from_bytes(&converted.output).unwrap();
    let deck = litchi_pptx::authoring::read_slide_content(&pptx).unwrap();
    let title = deck.slides[0].shapes[0].text.as_ref().unwrap();
    let sizes: Vec<_> = title.paragraphs[0]
        .runs
        .iter()
        .filter(|r| !r.line_break)
        .map(|r| {
            assert_eq!(r.props.latin.as_deref(), Some("Arial Black"));
            r.props.size
        })
        .collect();
    assert_eq!(sizes, [Some(4400), Some(3600)]);
    assert!(converted.report.converted(Category::CharacterFormatting) >= 2);
}
