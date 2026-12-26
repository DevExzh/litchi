use litchi_core::RGBColor;

use super::*;

fn frame(x: i64, y: i64, cx: i64, cy: i64) -> Option<Xfrm> {
    Some(Xfrm {
        x,
        y,
        cx,
        cy,
        ..Xfrm::default()
    })
}

fn rich_deck() -> Deck {
    let red = Color::Rgb(RGBColor::new(0xC0, 0x10, 0x20));
    let mut title = Shape::new(2, ShapeKind::Shape { text_box: false });
    title.placeholder = Some(Placeholder {
        kind: PlaceholderKind::Title,
        index: 0,
    });
    title.xfrm = frame(457_200, 274_320, 8_229_600, 1_143_000);
    title.text = Some(TextBody {
        props: BodyProps {
            warp: None,
            anchor: Some(Anchor::Middle),
            insets: Some([1, 2, 3, 4]),
            wrap: Some(true),
            autofit: Some(Autofit::Normal),
            vertical: false,
        },
        paragraphs: vec![Paragraph {
            props: ParaProps {
                align: Some(Align::Center),
                bullet: Bullet::Char {
                    character: '-',
                    font: Some("Arial".to_owned()),
                    size: Some(90_000),
                    color: Some(red),
                },
                ..ParaProps::default()
            },
            runs: vec![Run {
                text: "Typed title".to_owned(),
                props: RunProps {
                    bold: Some(true),
                    size: Some(3600),
                    color: Some(red),
                    latin: Some("Georgia".to_owned()),
                    link: Some(Link::Url("https://example.com/".to_owned())),
                    ..RunProps::default()
                },
                line_break: false,
                field: None,
            }],
            end_props: None,
        }],
    });
    let mut arrow = Shape::new(3, ShapeKind::Shape { text_box: false });
    arrow.xfrm = Some(Xfrm {
        rotation: 5_400_000,
        flip_h: true,
        ..frame(914_400, 2_743_200, 1_828_800, 914_400).unwrap_or_default()
    });
    arrow.geometry = Some(Geometry::Preset {
        preset: Preset::RightArrow,
        adjust: Vec::new(),
    });
    arrow.fill = Fill::Gradient {
        stops: vec![
            (0, red),
            (
                100_000,
                Color::Scheme(SchemeSlot::Accent(1), RGBColor::new(0, 0, 0)),
            ),
        ],
        angle: 2_700_000,
    };
    arrow.line = Line::Solid {
        color: red,
        width: Some(25_400),
        dash: Dash::Dash,
        head: None,
        tail: Some(ArrowHead {
            kind: Arrow::Triangle,
            width: ArrowSize::Large,
            length: ArrowSize::Small,
        }),
    };
    let mut table = Shape::new(
        4,
        ShapeKind::Table(Table {
            columns: vec![914_400, 914_400],
            rows: vec![(
                457_200,
                vec![
                    Cell {
                        text: TextBody::plain("a"),
                        fill: Some(Fill::Solid {
                            color: red,
                            alpha: 100_000,
                        }),
                        grid_span: 1,
                        row_span: 1,
                        borders: [None, None, None, None],
                    },
                    Cell {
                        text: TextBody::plain("b"),
                        grid_span: 1,
                        row_span: 1,
                        ..Cell::default()
                    },
                ],
            )],
        }),
    );
    table.xfrm = frame(914_400, 4_572_000, 1_828_800, 457_200);
    let mut slide = Slide::new(vec![title, arrow, table]);
    slide.notes = Some(TextBody::plain("Notes"));
    slide.hidden = true;
    slide.transition = Some(Transition {
        effect: TransitionEffect::Push,
        direction: Some(Direction::Up),
        speed: Speed::Slow,
        on_click: true,
        after_ms: Some(2000),
    });
    let mut timing = crate::animations::Sequence::new();
    timing.add(crate::animations::EffectInstance::new(
        2,
        crate::animations::Effect::Fade,
    ));
    slide.timing = Some(timing);
    slide.comments.push(Comment {
        author: "Ann".to_owned(),
        initials: "A".to_owned(),
        text: "Check".to_owned(),
        x: 15_875,
        y: 31_750,
        date: Some((2024, 5, 6, 7, 8, 9)),
    });
    let mut deck = Deck {
        width: 9_144_000,
        height: 6_858_000,
        ..Deck::default()
    };
    deck.masters.push(Master {
        layouts: vec![Layout {
            hide_master_shapes: false,
            name: Some("Title Only".to_owned()),
            role: LayoutRole::TitleOnly,
            shapes: Vec::new(),
            background: Some(Fill::Solid {
                color: red,
                alpha: 100_000,
            }),
        }],
        ..Master::default()
    });
    slide.layout = Some(0);
    deck.slides.push(slide);
    deck.custom_shows.push(CustomShow {
        name: "Short".to_owned(),
        slides: vec![0],
    });
    deck
}

#[test]
fn external_click_targets_preserve_control_octets_and_existing_escapes() {
    let mut deck = rich_deck();
    let link = Link::Url(
        "https://example.com/slides%20and\u{b}notes\u{85}x\u{80}y\u{9f}?a=1&b=2".to_owned(),
    );
    let shape = &mut deck.slides[0].shapes[0];
    shape.click = Some(link.clone());
    shape.text.as_mut().unwrap().paragraphs[0].runs[0]
        .props
        .link = Some(link);
    let package = write(&deck).unwrap();
    let reopened = read(&package).unwrap();
    let first = &reopened.slides[0].shapes[0];
    let expected = Some(Link::Url(
        "https://example.com/slides%20and%0Bnotes%C2%85x%C2%80y%C2%9F?a=1&b=2".to_owned(),
    ));
    assert_eq!(first.click, expected);
    assert_eq!(
        first.text.as_ref().unwrap().paragraphs[0].runs[0]
            .props
            .link,
        expected
    );
}

#[test]
fn a_written_deck_reads_back_typed() {
    let package = write(&rich_deck()).expect("writes");
    assert!(package.tolerance_report().is_clean());
    package.validate_master_layout_graph().expect("valid graph");
    let deck = read(&package).expect("reads");
    assert_eq!(deck.width, 9_144_000);
    let slide = &deck.slides[0];
    assert!(slide.hidden);
    assert_eq!(
        slide.notes.as_ref().map(TextBody::text).as_deref(),
        Some("Notes")
    );
    assert_eq!(slide.comments[0].text, "Check");
    assert_eq!(slide.comments[0].date, Some((2024, 5, 6, 7, 8, 9)));
    let transition = slide.transition.expect("transition");
    assert_eq!(transition.effect, TransitionEffect::Push);
    assert_eq!(transition.direction, Some(Direction::Up));
    assert_eq!(transition.after_ms, Some(2000));
    let timing = slide.timing.as_ref().expect("timing");
    assert_eq!(timing.len(), 1);
    assert_eq!(timing.animations[0].shape_id, 2);
    assert_eq!(timing.animations[0].effect, crate::animations::Effect::Fade);
    assert_eq!(deck.custom_shows[0].slides, vec![0]);
    assert_eq!(deck.masters[0].layouts[0].role, LayoutRole::TitleOnly);

    let title = &slide.shapes[0];
    assert_eq!(
        title.placeholder.map(|p| p.kind),
        Some(PlaceholderKind::Title)
    );
    let body = title.text.as_ref().expect("text");
    assert_eq!(body.props.anchor, Some(Anchor::Middle));
    assert_eq!(body.props.insets, Some([1, 2, 3, 4]));
    let paragraph = &body.paragraphs[0];
    assert_eq!(paragraph.props.align, Some(Align::Center));
    assert!(matches!(
        paragraph.props.bullet,
        Bullet::Char { character: '-', .. }
    ));
    let run = &paragraph.runs[0].props;
    assert_eq!(run.bold, Some(true));
    assert_eq!(run.size, Some(3600));
    assert_eq!(run.latin.as_deref(), Some("Georgia"));
    assert_eq!(
        run.color.map(Color::rgb),
        Some(RGBColor::new(0xC0, 0x10, 0x20))
    );
    assert_eq!(run.link, Some(Link::Url("https://example.com/".to_owned())));

    let arrow = &slide.shapes[1];
    let xfrm = arrow.xfrm.expect("xfrm");
    assert_eq!((xfrm.rotation, xfrm.flip_h), (5_400_000, true));
    assert!(matches!(
        arrow.geometry,
        Some(Geometry::Preset {
            preset: Preset::RightArrow,
            ..
        })
    ));
    assert!(matches!(&arrow.fill, Fill::Gradient { stops, angle: 2_700_000 } if stops.len() == 2));
    assert!(matches!(
        arrow.line,
        Line::Solid {
            width: Some(25_400),
            dash: Dash::Dash,
            tail: Some(ArrowHead {
                kind: Arrow::Triangle,
                ..
            }),
            ..
        }
    ));
    let ShapeKind::Table(table) = &slide.shapes[2].kind else {
        panic!("table expected");
    };
    assert_eq!(table.columns.len(), 2);
    assert_eq!(table.rows[0].1[1].text.text(), "b");
    assert!(matches!(table.rows[0].1[0].fill, Some(Fill::Solid { .. })));
}

#[test]
fn pictures_a_package_cannot_hold_are_left_out() {
    let mut deck = Deck {
        width: 9_144_000,
        height: 6_858_000,
        ..Deck::default()
    };
    deck.images.push(Image {
        bytes: b"pict".to_vec(),
        kind: PictureFormat::Pict,
    });
    let mut picture = Shape::new(
        2,
        ShapeKind::Picture {
            image: ImageRef(0),
            crop: Crop::default(),
        },
    );
    picture.xfrm = frame(0, 0, 914_400, 914_400);
    deck.slides.push(Slide::new(vec![picture]));
    let package = write(&deck).expect("writes");
    assert!(read(&package).expect("reads").slides[0].shapes.is_empty());
}

#[test]
fn opaque_ole_payload_round_trips_as_an_inert_package_part() {
    let mut deck = Deck {
        width: 9_144_000,
        height: 6_858_000,
        ..Deck::default()
    };
    let mut object = Shape::new(
        9,
        ShapeKind::Opaque {
            what: Opaque::OleObject,
            fallback: None,
            payload: Some(OpaquePayload {
                content_type: "application/vnd.openxmlformats-officedocument.oleObject".into(),
                bytes: b"inert embedded bytes".to_vec(),
                media_kind: None,
                target: None,
            }),
        },
    );
    object.xfrm = frame(914_400, 914_400, 1_828_800, 914_400);
    deck.slides.push(Slide::new(vec![object]));
    let package = write(&deck).expect("writes");
    let reopened = read(&package).expect("reads");
    let ShapeKind::Opaque {
        what: Opaque::OleObject,
        payload: Some(payload),
        ..
    } = &reopened.slides[0].shapes[0].kind
    else {
        panic!("opaque OLE payload expected");
    };
    assert_eq!(payload.bytes, b"inert embedded bytes");
}

#[test]
fn opaque_audio_payload_round_trips_as_inert_media() {
    let mut deck = Deck {
        width: 9_144_000,
        height: 6_858_000,
        ..Deck::default()
    };
    let mut audio = Shape::new(
        10,
        ShapeKind::Opaque {
            what: Opaque::Media,
            fallback: None,
            payload: Some(OpaquePayload {
                content_type: "audio/wav".into(),
                bytes: b"inert audio bytes".to_vec(),
                media_kind: Some(MediaKind::Audio),
                target: Some("/ppt/media/input.wav".into()),
            }),
        },
    );
    audio.xfrm = frame(914_400, 914_400, 1_828_800, 914_400);
    deck.slides.push(Slide::new(vec![audio]));
    let package = write(&deck).expect("writes");
    let reopened = read(&package).expect("reads");
    let ShapeKind::Opaque {
        what: Opaque::Media,
        payload: Some(payload),
        ..
    } = &reopened.slides[0].shapes[0].kind
    else {
        panic!("opaque audio payload expected");
    };
    assert_eq!(payload.media_kind, Some(MediaKind::Audio));
    assert_eq!(payload.content_type, "audio/wav");
    assert_eq!(payload.bytes, b"inert audio bytes");
}

#[test]
fn unreadable_constructs_become_issues() {
    let bytes = std::fs::read(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/microsoft-office/powerpoint/powerpoint-visual-objects.pptx"
    ))
    .expect("fixture");
    let package = crate::Package::from_bytes(&bytes).expect("opens");
    let deck = read(&package).expect("reads");
    assert!(
        deck.slides
            .iter()
            .flat_map(|slide| &slide.shapes)
            .any(|s| matches!(s.kind, ShapeKind::Chart(_)))
    );
    assert!(
        deck.issues
            .iter()
            .any(|issue| issue.subject == Subject::Diagrams && issue.effect == Effect::Flattened)
    );
    assert_eq!(deck.slides.len(), 5);
}

/// `PowerPoint` does not open a presentation whose view properties lack a
/// required element.
#[test]
fn a_written_deck_has_complete_view_properties() {
    let package = write(&rich_deck()).unwrap();
    let properties = crate::load_view_properties(
        package.opc().unwrap(),
        crate::view_properties::Limits::default(),
    )
    .unwrap()
    .expect("a view properties part");
    let normal = properties.normal.expect("the normal view");
    assert_eq!(normal.restored_left.size, 15_620);
    assert_eq!(normal.restored_top.size, 94_660);
}
