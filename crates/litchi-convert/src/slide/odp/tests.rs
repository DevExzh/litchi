use super::*;
use crate::{FileFormat, Options, convert, report::Recorder};

fn roundtrip(input: &[u8], target: FileFormat) -> Vec<u8> {
    convert(input, target, &Options::new()).unwrap().output
}
fn slide_content(s: &Slide) -> (Vec<String>, usize, usize) {
    fn add(shapes: &[Shape], v: &mut (Vec<String>, usize, usize)) {
        for shape in shapes {
            v.1 += 1;
            match &shape.kind {
                ShapeKind::Picture { .. } => v.2 += 1,
                ShapeKind::Table(t) => {
                    for (_, r) in &t.rows {
                        v.0.extend(r.iter().map(|c| c.text.text()));
                    }
                },
                ShapeKind::Group { children, .. } => add(children, v),
                _ => {},
            }
            if let Some(b) = &shape.text
                && !b.is_empty()
            {
                v.0.push(b.text());
            }
        }
    }
    let mut v = (vec![], 0, 0);
    add(&s.shapes, &mut v);
    v
}

#[test]
fn deck_text_geometry_picture_notes_and_timing_reopen_in_both_directions() {
    use litchi_pptx::animations::{Effect, EffectInstance, Sequence};
    let options = Options::new();
    let mut shape = Shape::new(2, ShapeKind::Shape { text_box: false });
    let mut text = TextBody::plain("One  two\nThree");
    text.paragraphs[0].runs[0].props.bold = Some(true);
    text.paragraphs[1].props.bullet = Bullet::Number {
        scheme: Numbering::RomanLowerPeriod,
        start_at: 1,
    };
    shape.xfrm = Some(Xfrm {
        x: 150_000,
        y: 200_000,
        cx: 720_000,
        cy: 360_000,
        ..Default::default()
    });
    shape.text = Some(text);
    shape.geometry = Some(Geometry::Custom(vec![Path {
        width: 100,
        height: 50,
        filled: true,
        stroked: true,
        commands: vec![
            PathCommand::MoveTo(2, 3),
            PathCommand::LineTo(90, 45),
            PathCommand::Close,
        ],
    }]));
    let mut picture = Shape::new(
        3,
        ShapeKind::Picture {
            image: ImageRef(0),
            crop: Crop::default(),
        },
    );
    picture.xfrm = shape.xfrm;
    let mut timing = Sequence::new();
    timing.add(EffectInstance::new(2, Effect::Fade));
    let deck = Deck {
        width: 9_144_000,
        height: 6_858_000,
        images: vec![Image {
            kind: PictureFormat::Png,
            bytes: include_bytes!(
                "../../../../../test-data/iwork/keynote/media-replacement-assets/poster.png"
            )
            .to_vec(),
        }],
        slides: vec![Slide {
            shapes: vec![shape, picture],
            notes: Some(TextBody::plain("Speaker notes")),
            timing: Some(timing),
            ..Default::default()
        }],
        ..Default::default()
    };
    let pptx = litchi_pptx::authoring::write(&deck)
        .unwrap()
        .to_bytes()
        .unwrap();
    let odp = roundtrip(&pptx, FileFormat::Odp);
    let bytes = roundtrip(&odp, FileFormat::Pptx);
    let reread =
        litchi_pptx::authoring::read(&litchi_pptx::Package::from_bytes(&bytes).unwrap()).unwrap();
    let final_odp = roundtrip(&bytes, FileFormat::Odp);
    let again = read(&final_odp, &mut Recorder::new(&options)).unwrap().deck;
    for restored in [&reread, &again] {
        let s = &restored.slides[0];
        assert_eq!(slide_content(s), slide_content(&deck.slides[0]));
        assert_eq!(s.shapes[0].geometry, deck.slides[0].shapes[0].geometry);
        assert_eq!(
            s.shapes[0].text.as_ref().unwrap().paragraphs[0].runs[0]
                .props
                .bold,
            Some(true)
        );
        assert!(matches!(
            s.shapes[0].text.as_ref().unwrap().paragraphs[1]
                .props
                .bullet,
            Bullet::Number {
                scheme: Numbering::RomanLowerPeriod,
                ..
            }
        ));
        assert_eq!(s.notes.as_ref().unwrap().text(), "Speaker notes");
        assert_eq!(
            s.timing.as_ref().unwrap().animations[0].effect,
            Effect::Fade
        );
        assert_eq!(restored.images[0].bytes, deck.images[0].bytes);
    }
}

#[test]
fn ppt_slide_text_survives_an_odp_export() {
    let input = include_bytes!(
        "../../../../../test-data/microsoft-office/powerpoint/powerpoint-text-table.ppt"
    );
    let options = Options::new();
    let source = crate::slide::ppt_read::read(
        &litchi_ppt::Package::from_bytes(input).unwrap(),
        &mut Recorder::new(&options),
    )
    .unwrap()
    .deck;
    let target = read(
        &roundtrip(input, FileFormat::Odp),
        &mut Recorder::new(&options),
    )
    .unwrap()
    .deck;
    assert_eq!(
        source.slides.iter().map(slide_content).collect::<Vec<_>>(),
        target.slides.iter().map(slide_content).collect::<Vec<_>>()
    );
}
