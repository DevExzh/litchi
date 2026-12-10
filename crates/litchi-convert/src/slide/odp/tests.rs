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

#[test]
fn horizontal_and_vertical_table_continuations_remain_distinct() {
    let input = include_bytes!("../../../../../test-data/odf/odp/cellspan.odp");
    let output = roundtrip(input, FileFormat::Pptx);
    let deck =
        litchi_pptx::authoring::read(&litchi_pptx::Package::from_bytes(&output).unwrap()).unwrap();
    let t = deck.slides[0]
        .shapes
        .iter()
        .find_map(|s| match &s.kind {
            ShapeKind::Table(t) => Some(t),
            _ => None,
        })
        .unwrap();
    let horizontal = &t.rows[0].1[2];
    let vertical = &t.rows[2].1[0];
    assert_eq!((horizontal.grid_span, horizontal.row_span), (0, 1));
    assert_eq!((vertical.grid_span, vertical.row_span), (1, 0));
}

#[test]
fn a_chart_with_a_local_table_keeps_its_editable_series() {
    let input = include_bytes!(
        "../../../../../test-data/libreoffice-core/chart2/qa/extras/data/odp/tdf121189.odp"
    );
    let options = Options::new();
    let deck = read(input, &mut Recorder::new(&options)).unwrap().deck;
    let chart = deck.slides[0]
        .shapes
        .iter()
        .find_map(|s| match &s.kind {
            ShapeKind::Chart(spec) => Some(spec),
            _ => None,
        })
        .unwrap();
    assert_eq!(chart.series().len(), 3);
    assert_eq!(chart.series()[0].values, [9.1, 2.4, 3.1, 4.3]);
    assert_eq!(chart.categories(), ["Row 1", "Row 2", "Row 3", "Row 4"]);
}

#[test]
fn impress_hyperlinks_hold_the_display_text_directly() {
    use litchi_odf_common::namespace::{TEXTNS, XLINKNS};
    let source =
        include_bytes!("../../../../../test-data/unified-ops/acceptance-fixtures/parts.odp");
    let output = roundtrip(&roundtrip(source, FileFormat::Pptx), FileFormat::Odp);
    let package = litchi_odp::Package::from_bytes(&output).unwrap();
    let presentation = package.presentation().unwrap();
    let xml = roxmltree::Document::parse(presentation.content_xml()).unwrap();
    let link = xml
        .descendants()
        .find(|n| {
            n.has_tag_name((TEXTNS, "a"))
                && n.attribute((XLINKNS, "href")) == Some("https://example.com/")
        })
        .unwrap();
    assert_eq!(link.text(), Some("example"));
}

#[test]
fn ppt_paragraph_styles_keep_an_explicit_final_empty_paragraph() {
    let source = include_bytes!(
        "../../../../../test-data/libreoffice-core/sd/qa/unit/data/odp/trailing-paragraphs.odp"
    );
    let output = roundtrip(&roundtrip(source, FileFormat::Ppt), FileFormat::Odp);
    let opts = Options::new();
    let b = read(&output, &mut Recorder::new(&opts)).unwrap().deck;
    let text = b.slides[0]
        .shapes
        .iter()
        .filter_map(|s| s.text.as_ref())
        .find(|t| t.text().contains("textbox"))
        .unwrap();
    assert_eq!(text.text(), "textbox\n\n");
}
