use super::*;
use crate::{FileFormat, Options, convert, report::Recorder};

fn read(input: &[u8], rec: &mut Recorder<'_>) -> crate::Result<SourceDeck> {
    super::read(input, FileFormat::Odp, rec)
}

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

fn odp(styles: &str, page: &str) -> Vec<u8> {
    let page_style = if styles.contains(r#"style:name="dp1""#) {
        r#" draw:style-name="dp1""#
    } else {
        ""
    };
    crate::shared::odf::package::sample(
        crate::shared::odf::package::Kind::Presentation,
        styles,
        &format!(r#"<draw:page draw:name="p1"{page_style}>{page}</draw:page>"#),
    )
}

fn deck_of(input: &[u8]) -> (Deck, crate::Report) {
    let options = Options::new();
    let mut rec = Recorder::new(&options);
    let deck = read(input, &mut rec).unwrap().deck;
    (deck, rec.finish(()).report)
}

fn refusal(input: &[u8]) -> String {
    let options = Options::new();
    let error = read(input, &mut Recorder::new(&options)).err().unwrap();
    assert!(matches!(error, crate::Error::Read { .. }), "{error:?}");
    format!("{error:?}")
}

fn content(odp: &[u8]) -> String {
    litchi_odp::Package::from_bytes(odp)
        .unwrap()
        .presentation()
        .unwrap()
        .content_xml()
        .to_owned()
}

const BOX: &str = r#"<draw:custom-shape svg:x="1cm" svg:y="1cm" svg:width="2cm" svg:height="2cm"><text:p>x</text:p><draw:enhanced-geometry draw:type="rectangle"/></draw:custom-shape>"#;

fn nest(depth: usize) -> String {
    let mut g = BOX.to_owned();
    for _ in 0..depth {
        g = format!("<draw:g>{g}</draw:g>");
    }
    g
}

#[test]
fn deep_groups_and_space_runs_are_refused_without_exhausting_the_process() {
    assert!(refusal(&odp("", &nest(20_000))).contains("Depth"));
    // Within the XML ceiling but beyond the group ceiling.
    assert!(refusal(&odp("", &nest(300))).contains("Depth"));
    let (deck, _) = deck_of(&odp("", &nest(20)));
    assert_eq!(deck.slides[0].shapes.len(), 1);
    let spaces = format!(
        r#"<draw:frame svg:x="1cm" svg:y="1cm" svg:width="2cm" svg:height="2cm"><draw:text-box><text:p>{}</text:p></draw:text-box></draw:frame>"#,
        r#"<text:s text:c="200000000"/>"#.repeat(30)
    );
    assert!(refusal(&odp("", &spaces)).contains("ContentBytes"));
    // Every paragraph draws on the same allowance.
    let half = crate::shared::odf::read::MAX_EXPANDED_SPACES / 2 + 1;
    let frame = format!(
        r#"<draw:frame svg:x="1cm" svg:y="1cm" svg:width="2cm" svg:height="2cm"><draw:text-box><text:p><text:s text:c="{half}"/></text:p></draw:text-box></draw:frame>"#
    );
    assert!(refusal(&odp("", &frame.repeat(2))).contains("ContentBytes"));
}

#[test]
fn repeated_table_text_uses_the_document_allowance() {
    let frame = r#"<draw:frame><table:table><table:table-row table:number-rows-repeated="17"><table:table-cell table:number-columns-repeated="16"><text:p><text:s text:c="65536"/></text:p></table:table-cell></table:table-row></table:table></draw:frame>"#;
    assert!(refusal(&odp("", frame)).contains("ContentBytes"));
}

#[test]
fn lines_keep_their_direction_and_shapes_their_mirroring() {
    let page = concat!(
        r#"<draw:line svg:x1="20cm" svg:y1="2cm" svg:x2="14cm" svg:y2="8cm"/>"#,
        r#"<draw:custom-shape svg:x="1cm" svg:y="1cm" svg:width="2cm" svg:height="2cm"><draw:enhanced-geometry draw:type="right-triangle" draw:mirror-horizontal="true"/></draw:custom-shape>"#,
        r#"<draw:custom-shape svg:x="4cm" svg:y="1cm" svg:width="2cm" svg:height="2cm"><draw:enhanced-geometry draw:type="round-rectangle" draw:modifiers="10800"/></draw:custom-shape>"#,
    );
    let (deck, report) = deck_of(&odp("", page));
    assert!(report.findings().is_empty(), "{:?}", report.findings());
    let shapes = &deck.slides[0].shapes;
    let line = shapes[0].xfrm.unwrap();
    assert!(line.flip_h && !line.flip_v);
    assert!(matches!(
        shapes[0].geometry,
        Some(Geometry::Preset {
            preset: Preset::Line,
            ..
        })
    ));
    assert!(shapes[1].xfrm.unwrap().flip_h);
    assert!(matches!(
        &shapes[2].geometry,
        Some(Geometry::Preset { preset: Preset::RoundRect, adjust }) if adjust == &[("adj".to_owned(), 50_000)]
    ));
    let pptx = roundtrip(&odp("", page), FileFormat::Pptx);
    let xml = content(&roundtrip(&pptx, FileFormat::Odp));
    assert!(xml.contains(r#"svg:x1="20cm" svg:y1="2cm" svg:x2="14cm" svg:y2="8cm""#));
    assert!(xml.contains(r#"draw:type="right-triangle" draw:mirror-horizontal="true""#));
    assert!(xml.contains(r#"draw:type="round-rectangle" draw:modifiers="10800""#));
}

#[test]
fn presets_draw_and_text_precedes_geometry() {
    let options = Options::new();
    let shape = |id, preset: &str| {
        let mut s = Shape::new(id, ShapeKind::Shape { text_box: false });
        s.xfrm = Some(Xfrm {
            cx: 720_000,
            cy: 360_000,
            ..Default::default()
        });
        s.geometry = Some(Geometry::Preset {
            preset: preset.parse().unwrap(),
            adjust: vec![],
        });
        s.text = Some(TextBody::plain("t"));
        s.description = Some("alt".into());
        s
    };
    let deck = Deck {
        slides: vec![Slide {
            shapes: vec![shape(2, "rightArrow"), shape(3, "line"), shape(4, "wave")],
            ..Default::default()
        }],
        ..Default::default()
    };
    let mut rec = Recorder::new(&options);
    let xml = content(&write(deck.clone().into(), &mut rec).unwrap());
    assert!(xml.contains(r#"draw:type="right-arrow""#));
    assert!(xml.contains(r#"draw:enhanced-path="M 0 0 L 21600 21600 F N""#));
    assert!(xml.contains(r#"draw:type="ooxml-wave" draw:enhanced-path"#));
    let doc = roxmltree::Document::parse(&xml).unwrap();
    for shape in doc
        .descendants()
        .filter(|n| n.tag_name().name() == "custom-shape")
    {
        let order: Vec<_> = shape
            .children()
            .filter(|n| n.is_element())
            .map(|n| n.tag_name().name())
            .collect();
        assert_eq!(order, ["desc", "p", "enhanced-geometry"]);
    }
    let report = rec.finish(()).report;
    assert_eq!(report.findings().len(), 1, "{:?}", report.findings());
}

#[test]
fn rotated_groups_place_their_members_on_the_page() {
    let options = Options::new();
    let member = |id, x| {
        let mut s = Shape::new(id, ShapeKind::Shape { text_box: false });
        s.xfrm = Some(Xfrm {
            x,
            y: 0,
            cx: 100,
            cy: 100,
            ..Default::default()
        });
        s.geometry = Some(Geometry::Preset {
            preset: Preset::Rect,
            adjust: vec![],
        });
        s
    };
    let mut group = Shape::new(
        2,
        ShapeKind::Group {
            children: vec![member(3, 0), member(4, 900)],
            child: (0, 0, 1000, 100),
        },
    );
    group.xfrm = Some(Xfrm {
        x: 1_000_000,
        y: 1_000_000,
        cx: 1000,
        cy: 100,
        rotation: 90 * 60_000,
        ..Default::default()
    });
    let deck = Deck {
        slides: vec![Slide {
            shapes: vec![group],
            ..Default::default()
        }],
        ..Default::default()
    };
    let mut rec = Recorder::new(&options);
    let odp = write(deck.clone().into(), &mut rec).unwrap();
    let (back, _) = deck_of(&odp);
    let ShapeKind::Group { children, .. } = &back.slides[0].shapes[0].kind else {
        panic!()
    };
    // The members stack vertically about the group's centre.
    let centres: Vec<_> = children
        .iter()
        .map(|c| {
            let x = c.xfrm.unwrap();
            assert_eq!(x.rotation, 90 * 60_000);
            (
                (x.x + x.cx / 2 - 1_000_500).abs() < 2,
                x.y + x.cy / 2 - 1_000_050,
            )
        })
        .collect();
    assert!(centres[0].0 && centres[1].0);
    assert!((centres[0].1 + 450).abs() < 2 && (centres[1].1 - 450).abs() < 2);
}

#[test]
fn hidden_slides_use_the_drawing_page_style() {
    let style = r#"<style:style style:name="dp1" style:family="drawing-page"><style:drawing-page-properties presentation:visibility="hidden"/></style:style>"#;
    let (deck, _) = deck_of(&odp(style, BOX));
    assert!(deck.slides[0].hidden);
    let options = Options::new();
    let xml = content(&write(deck.clone().into(), &mut Recorder::new(&options)).unwrap());
    let doc = roxmltree::Document::parse(&xml).unwrap();
    let page = doc
        .descendants()
        .find(|n| n.tag_name().name() == "page")
        .unwrap();
    assert!(page.attributes().all(|a| a.name() != "visibility"));
    assert!(xml.contains(r#"<style:drawing-page-properties presentation:visibility="hidden"/>"#));
}

#[test]
fn impress_effect_nodes_are_one_effect_each_and_exits_stay_exits() {
    use litchi_pptx::animations::Effect;
    let page = concat!(
        r#"<draw:custom-shape xml:id="id1" svg:x="1cm" svg:y="1cm" svg:width="2cm" svg:height="2cm"><text:p>a</text:p><draw:enhanced-geometry draw:type="rectangle"/></draw:custom-shape>"#,
        r#"<draw:custom-shape xml:id="id2" svg:x="4cm" svg:y="1cm" svg:width="2cm" svg:height="2cm"><text:p>b</text:p><draw:enhanced-geometry draw:type="rectangle"/></draw:custom-shape>"#,
        r#"<anim:par presentation:node-type="timing-root"><anim:seq presentation:node-type="main-sequence">"#,
        r#"<anim:par smil:begin="next"><anim:par smil:begin="0s"><anim:par smil:begin="0s" smil:fill="hold" presentation:node-type="on-click" presentation:preset-class="entrance" presentation:preset-id="ooo-entrance-fade-in"><anim:set smil:begin="0s" smil:dur="0.001s" smil:fill="hold" smil:targetElement="id1" smil:attributeName="visibility" smil:to="visible"/><anim:transitionFilter smil:dur="0.5s" smil:targetElement="id1" smil:type="fade" smil:subtype="crossfade"/></anim:par></anim:par></anim:par>"#,
        r#"<anim:par smil:begin="next"><anim:par smil:begin="0s"><anim:par smil:begin="0s" smil:fill="hold" presentation:node-type="on-click" presentation:preset-class="exit" presentation:preset-id="ooo-exit-fade-out"><anim:transitionFilter smil:dur="0.5s" smil:targetElement="id2" smil:type="fade" smil:subtype="crossfade" smil:mode="out"/><anim:set smil:begin="0.5s" smil:dur="0.001s" smil:fill="hold" smil:targetElement="id2" smil:attributeName="visibility" smil:to="hidden"/></anim:par></anim:par></anim:par>"#,
        r#"</anim:seq></anim:par>"#,
    );
    let (deck, report) = deck_of(&odp("", page));
    assert!(report.findings().is_empty(), "{:?}", report.findings());
    let effects = &deck.slides[0].timing.as_ref().unwrap().animations;
    assert_eq!(effects.len(), 2);
    assert_eq!(
        (effects[0].shape_id, &effects[0].effect),
        (2, &Effect::Fade)
    );
    assert_eq!(
        (effects[1].shape_id, &effects[1].effect),
        (3, &Effect::Custom("exit:10".into()))
    );
    let options = Options::new();
    let xml = content(&write(deck.clone().into(), &mut Recorder::new(&options)).unwrap());
    assert!(xml.contains(
        r#"presentation:preset-class="exit" presentation:preset-id="ooo-exit-fade-out""#
    ));
    assert!(xml.contains(r#"smil:mode="out""#));
    let (again, _) = deck_of(&write(deck.clone().into(), &mut Recorder::new(&options)).unwrap());
    assert_eq!(
        &again.slides[0].timing.as_ref().unwrap().animations,
        effects
    );
}

#[test]
fn pptx_filters_run_on_the_target_shape_for_the_effect_duration() {
    for (ty, filter) in [
        ("fade", "fade"),
        ("barWipe", "wipe(left)"),
        ("barnDoorWipe", "barn(outVertical)"),
    ] {
        for (class, transition) in [("entrance", "in"), ("exit", "out")] {
            let shape = BOX.replace(
                "<draw:custom-shape ",
                r#"<draw:custom-shape xml:id="shape" "#,
            );
            let page = format!(
                r#"{shape}<anim:par presentation:node-type="on-click" presentation:preset-class="{class}"><anim:transitionFilter smil:targetElement="shape" smil:type="{ty}" smil:dur="0.75s"/></anim:par>"#
            );
            let bytes = roundtrip(&odp("", &page), FileFormat::Pptx);
            let pkg = litchi_pptx::Package::from_bytes(&bytes).unwrap();
            let deck = litchi_pptx::authoring::read(&pkg).unwrap();
            let timing = deck.slides[0]
                .timing
                .as_ref()
                .unwrap()
                .preserved_timing_xml()
                .unwrap();
            assert!(
                timing.contains(&format!(
                    r#"<p:animEffect transition="{transition}" filter="{filter}""#
                )),
                "{timing}"
            );
            assert!(timing.contains(r#"dur="750" fill="hold"/><p:tgtEl><p:spTgt spid="2"/>"#));
            if class == "exit" {
                assert!(timing.contains(r#"<p:cond delay="750"/>"#));
            }
        }
    }
}

#[test]
fn an_unmapped_transition_filter_reports_animation_degradation() {
    let shape = BOX.replace(
        "<draw:custom-shape ",
        r#"<draw:custom-shape xml:id="shape" "#,
    );
    let page = format!(
        r#"{shape}<anim:par presentation:node-type="on-click" presentation:preset-class="entrance"><anim:transitionFilter smil:targetElement="shape" smil:type="spiralWipe" smil:dur="1s"/></anim:par>"#
    );
    let src = odp("", &page);
    let output = convert(&src, FileFormat::Pptx, &Options::new()).unwrap();
    assert!(
        output
            .report
            .findings_in(crate::Category::Animations)
            .any(|f| f.severity == crate::Severity::Degraded)
    );
    assert!(matches!(
        convert(
            &src,
            FileFormat::Pptx,
            &Options::new().on_loss(crate::OnLoss::Fail)
        ),
        Err(crate::Error::LossRefused { .. })
    ));
}

#[test]
fn unused_default_styles_report_nothing() {
    let styles = r#"<style:style style:name="unused" style:family="graphic"><style:graphic-properties draw:shadow="visible" draw:fill-hatch-name="x"/></style:style><style:style style:name="used" style:family="graphic"><style:graphic-properties draw:shadow="visible"/></style:style>"#;
    let (_, report) = deck_of(&odp(styles, BOX));
    assert!(report.findings().is_empty(), "{:?}", report.findings());
    let used = BOX.replace(
        "<draw:custom-shape ",
        r#"<draw:custom-shape draw:style-name="used" "#,
    );
    let (_, report) = deck_of(&odp(styles, &used));
    assert_eq!(report.findings().len(), 1);
}

#[test]
fn hidden_shapes_sit_on_a_hidden_layer() {
    let (mut deck, _) = deck_of(&odp("", BOX));
    deck.slides[0].shapes[0].hidden = true;
    let options = Options::new();
    let bytes = write(deck.clone().into(), &mut Recorder::new(&options)).unwrap();
    let xml = content(&bytes);
    assert!(xml.contains(r#"draw:layer="hidden""#));
    assert!(!xml.contains("draw:display"));
    let (back, _) = deck_of(&bytes);
    assert!(back.slides[0].shapes[0].hidden);
}

#[test]
fn column_bands_share_the_document_expansion_allowance() {
    let spaces = crate::shared::odf::read::MAX_EXPANDED_SPACES.saturating_sub(24);
    let page = format!(
        r#"<draw:frame><draw:text-box><text:p><text:s text:c="{spaces}"/></text:p></draw:text-box></draw:frame><draw:frame><table:table><table:table-column table:number-columns-repeated="2"/><table:table-column table:number-columns-repeated="2"/></table:table></draw:frame>"#
    );
    assert!(refusal(&odp("", &page)).contains("ContentBytes"));
}

#[test]
fn stacking_respects_links_groups_and_stable_ties() {
    let page = r#"<draw:rect draw:name="front" draw:z-index="3"/><draw:a xlink:href="https://example.org/"><draw:rect draw:name="back" draw:z-index="0"/></draw:a><draw:g draw:z-index="2"><draw:rect draw:name="one" draw:z-index="1"/><draw:rect draw:name="zero" draw:z-index="0"/><draw:rect draw:name="two" draw:z-index="1"/></draw:g>"#;
    let (deck, _) = deck_of(&odp("", page));
    let shapes = &deck.slides[0].shapes;
    assert_eq!(shapes[0].name.as_deref(), Some("back"));
    assert!(shapes[0].click.is_some());
    let ShapeKind::Group { children, .. } = &shapes[1].kind else {
        panic!("expected the middle group")
    };
    assert_eq!(
        children
            .iter()
            .map(|s| s.name.as_deref().unwrap())
            .collect::<Vec<_>>(),
        ["zero", "one", "two"]
    );
}

#[test]
fn circle_and_ellipse_radii_determine_their_bounding_boxes() {
    let (deck, _) = deck_of(&odp(
        "",
        r#"<draw:circle svg:cx="6cm" svg:cy="4cm" svg:r="2cm"/><draw:ellipse svg:cx="10cm" svg:cy="8cm" svg:rx="3cm" svg:ry="1cm"/>"#,
    ));
    for (shape, xywh) in deck.slides[0]
        .shapes
        .iter()
        .zip([[4, 2, 4, 4], [7, 7, 6, 2]])
    {
        let x = shape.xfrm.unwrap();
        assert_eq!([x.x, x.y, x.cx, x.cy], xywh.map(|cm| cm * 360000));
    }
}

#[test]
fn wrapped_table_rows_retain_their_document_order() {
    let row = |text| {
        format!(
            "<table:table-row><table:table-cell><text:p>{text}</text:p></table:table-cell></table:table-row>"
        )
    };
    let page = format!(
        "<draw:frame><table:table><table:table-header-rows>{}</table:table-header-rows><table:table-row-group><table:table-rows>{}</table:table-rows></table:table-row-group>{}</table:table></draw:frame>",
        row("Head"),
        row("Group"),
        row("Tail")
    );
    let (deck, report) = deck_of(&odp("", &page));
    assert_eq!(slide_content(&deck.slides[0]).0, ["Head", "Group", "Tail"]);
    assert!(report.findings_in(crate::Category::Tables).next().is_some());
}

#[test]
fn emitted_shape_ids_are_unique_and_only_unambiguous_targets_are_animated() {
    use litchi_pptx::animations::{Effect, EffectInstance, Sequence};
    let shape = |id| Shape::new(id, ShapeKind::Shape { text_box: true });
    let mut timing = Sequence::new();
    for id in [0, 7] {
        timing.add(EffectInstance::new(id, Effect::Appear));
    }
    let deck = Deck {
        slides: vec![Slide {
            shapes: vec![shape(0), shape(0), shape(7)],
            timing: Some(timing),
            ..Default::default()
        }],
        ..Default::default()
    };
    let options = Options::new();
    let mut rec = Recorder::new(&options);
    let xml = content(&write(deck.into(), &mut rec).unwrap());
    let doc = roxmltree::Document::parse(&xml).unwrap();
    let ids: Vec<_> = doc
        .descendants()
        .filter_map(|n| n.attribute(("http://www.w3.org/XML/1998/namespace", "id")))
        .collect();
    assert_eq!(ids.len(), 3);
    assert_eq!(
        ids.iter().collect::<std::collections::HashSet<_>>().len(),
        3
    );
    let targets: Vec<_> = doc
        .descendants()
        .filter_map(|n| n.attribute((litchi_odf_common::namespace::SMILNS, "targetElement")))
        .collect();
    assert_eq!(targets, [ids[2]]);
    assert!(
        rec.finish(())
            .report
            .findings_in(crate::Category::Animations)
            .next()
            .is_some()
    );
}

#[test]
fn slide_comments_produce_a_loss_instead_of_invalid_page_children() {
    let deck = Deck {
        slides: vec![Slide {
            comments: vec![Comment {
                author: "A".into(),
                initials: "A".into(),
                text: "note".into(),
                x: 0,
                y: 0,
                date: None,
            }],
            ..Default::default()
        }],
        ..Default::default()
    };
    let opts = Options::new();
    let mut rec = Recorder::new(&opts);
    let xml = content(&write(deck.into(), &mut rec).unwrap());
    assert!(!xml.contains("<office:annotation"));
    assert_eq!(
        rec.finish(())
            .report
            .findings_in(crate::Category::Comments)
            .count(),
        1
    );
}

#[test]
fn negative_shape_padding_is_clamped_and_reported() {
    let mut t = TextBody::plain("Box");
    t.props.insets = Some([-360000, 360000, 0, 0]);
    let mut s = Shape::new(4, ShapeKind::Shape { text_box: true });
    s.text = Some(t);
    let deck = Deck {
        slides: vec![Slide {
            shapes: vec![s],
            ..Default::default()
        }],
        ..Default::default()
    };
    let opts = Options::new();
    let mut rec = Recorder::new(&opts);
    let xml = content(&write(deck.into(), &mut rec).unwrap());
    assert!(xml.contains(r#"fo:padding-left="0cm""#));
    assert!(xml.contains(r#"fo:padding-top="1cm""#));
    assert!(
        rec.finish(())
            .report
            .findings_in(crate::Category::Shapes)
            .next()
            .is_some()
    );
}

#[test]
fn named_odp_shapes_report_their_missing_names_on_the_legacy_slide_route() {
    let page = BOX.replace(
        "<draw:custom-shape ",
        r#"<draw:custom-shape draw:name="Named rectangle" "#,
    );
    let src = odp("", &page);
    assert!(
        convert(&src, FileFormat::Ppt, &Options::new())
            .unwrap()
            .report
            .findings_in(crate::Category::Shapes)
            .next()
            .is_some()
    );
}

#[test]
fn notes_page_drawings_keep_cue_text_and_report_their_layout() {
    let page = r#"<presentation:notes><draw:rect><text:p>Cue</text:p></draw:rect><draw:g><draw:rect><text:p>Runbook</text:p></draw:rect></draw:g><draw:frame><table:table><table:table-row><table:table-cell><text:p>Prompt</text:p></table:table-cell></table:table-row></table:table></draw:frame></presentation:notes>"#;
    let (deck, report) = deck_of(&odp("", page));
    assert_eq!(
        deck.slides[0].notes.as_ref().unwrap().text(),
        "Cue\nRunbook\nPrompt"
    );
    assert!(
        report
            .findings_in(crate::Category::SpeakerNotes)
            .next()
            .is_some()
    );
}

#[test]
fn distinct_notes_masters_report_their_unrepresented_content() {
    use crate::shared::odf::package::{self, Kind, StylesXml};
    let masters=["First","Second"].map(|name|format!(r#"<style:master-page style:name="{name}"><presentation:notes><draw:rect><text:p>{name}</text:p></draw:rect></presentation:notes></style:master-page>"#)).join("");
    let content = package::content_xml(
        Kind::Presentation,
        "",
        "",
        r#"<draw:page draw:name="A" draw:master-page-name="First"/><draw:page draw:name="B" draw:master-page-name="Second"/>"#,
    );
    let input = package::write(Kind::Presentation, &Options::new(), |p| {
        p.add_xml("content.xml", content.as_bytes())?;
        p.add_xml(
            "styles.xml",
            StylesXml {
                master_styles: masters,
                ..Default::default()
            }
            .to_xml()
            .as_bytes(),
        )
    })
    .unwrap();
    let (_, report) = deck_of(&input);
    assert!(
        report
            .findings_in(crate::Category::SpeakerNotes)
            .next()
            .is_some()
    );
}

#[test]
fn shape_rotations_accumulate_and_rotate_prior_translations() {
    let page = r#"<draw:rect draw:transform="rotate(0.5) rotate(0.5)" svg:width="3cm" svg:height="1cm"/><draw:rect draw:transform="translate(4cm 2cm) rotate(0.5)" svg:width="3cm" svg:height="1cm"/><draw:rect draw:transform="rotate(0.5) translate(4cm 2cm)" svg:width="3cm" svg:height="1cm"/>"#;
    let (deck, _) = deck_of(&odp("", page));
    let shapes = &deck.slides[0].shapes;
    assert_eq!(
        shapes[0].xfrm.unwrap().rotation,
        (-1f64.to_degrees() * 60000.).round() as i32
    );
    let (a, b) = (shapes[1].xfrm.unwrap(), shapes[2].xfrm.unwrap());
    let (sin, cos) = 0.5_f64.sin_cos();
    assert!((a.x - b.x - ((cos - 1.) * 1_440_000. + sin * 720_000.).round() as i64).abs() <= 1);
    assert!((a.y - b.y - ((cos - 1.) * 720_000. - sin * 1_440_000.).round() as i64).abs() <= 1);
}

#[test]
fn rectangle_corner_radius_sets_the_round_rect_adjustment() {
    let (deck, _) = deck_of(&odp(
        "",
        r#"<draw:rect draw:corner-radius="5mm" svg:width="4cm" svg:height="2cm"/>"#,
    ));
    assert!(
        matches!(&deck.slides[0].shapes[0].geometry,Some(Geometry::Preset{preset:Preset::RoundRect,adjust}) if adjust==&[("adj".into(),25_000)])
    );
}

#[test]
fn dashed_table_borders_keep_their_line_pattern() {
    let styles = r##"<style:style style:name="c" style:family="table-cell"><style:table-cell-properties fo:border="1pt dashed #ff0000"/></style:style>"##;
    let page = r#"<draw:frame><table:table><table:table-row><table:table-cell table:style-name="c"/></table:table-row></table:table></draw:frame>"#;
    let (deck, _) = deck_of(&odp(styles, page));
    let ShapeKind::Table(table) = &deck.slides[0].shapes[0].kind else {
        panic!("expected table")
    };
    assert!(matches!(
        &table.rows[0].1[0].borders[0],
        Some(Line::Solid {
            dash: Dash::Dash,
            ..
        })
    ));
}

#[test]
fn looking_up_a_drawing_switch_does_not_consume_unsupported_values() {
    let input = odp(
        "",
        r#"<draw:rect draw:display="printer" svg:width="1cm" svg:height="1cm"/>"#,
    );
    let (_, report) = deck_of(&input);
    assert!(
        report
            .findings_in(crate::Category::Shapes)
            .any(|v| format!("{:?}", v.reason).contains("}display"))
    );
}

#[test]
fn list_levels_preserve_the_label_width_and_bullet_font() {
    let styles = r#"<text:list-style style:name="L"><text:list-level-style-bullet text:level="1" text:bullet-char="•"><style:list-level-properties text:space-before="1cm" text:min-label-width="0.5cm"/><style:text-properties fo:font-family="Bullet Font"/></text:list-level-style-bullet></text:list-style>"#;
    let page = r#"<draw:rect><text:list text:style-name="L"><text:list-item><text:p>Point</text:p></text:list-item></text:list></draw:rect>"#;
    let (deck, _) = deck_of(&odp(styles, page));
    let p = &deck.slides[0].shapes[0].text.as_ref().unwrap().paragraphs[0].props;
    assert_eq!((p.margin_left, p.indent), (Some(540000), Some(-180000)));
    assert!(matches!(&p.bullet,Bullet::Char{font:Some(s),..} if s=="Bullet Font"));
}

#[test]
fn referenced_master_outline_selects_level_font_and_bullet_properties() {
    use crate::shared::odf::package::{self, Kind, StylesXml};
    let styles=StylesXml{styles:r#"<style:style style:family="presentation" style:name="M-outline1"><style:graphic-properties><text:list-style><text:list-level-style-bullet text:level="1" text:bullet-char="*"><style:text-properties fo:font-size="75%"/></text:list-level-style-bullet></text:list-style></style:graphic-properties><style:text-properties fo:font-weight="bold"/></style:style>"#.into(),master_styles:r#"<style:master-page style:name="M"><draw:frame presentation:class="outline" presentation:style-name="M-outline1"><draw:text-box/></draw:frame></style:master-page>"#.into(),..Default::default()};
    let options = Options::new();
    let input = package::write(Kind::Presentation, &options, |p| {
        p.add_xml("styles.xml", styles.to_xml().as_bytes())?;
        p.add_xml(
            "content.xml",
            package::content_xml(
                Kind::Presentation,
                "",
                "",
                r#"<draw:page draw:name="P" draw:master-page-name="M"/>"#,
            )
            .as_bytes(),
        )
    })
    .unwrap();
    let (deck, _) = deck_of(&input);
    let (p, r) = &deck.masters[0].body_style.levels[0];
    assert_eq!(r.bold, Some(true));
    assert!(matches!(
        p.bullet,
        Bullet::Char {
            character: '*',
            size: Some(75_000),
            ..
        }
    ));
}

#[test]
fn wrong_namespace_style_definitions_cannot_satisfy_a_font_reference() {
    let styles = r#"<x:font-face xmlns:x="urn:extension" style:name="F" svg:font-family="Alias"/><style:style style:family="text" style:name="S"><style:text-properties style:font-name="F"/></style:style>"#;
    let input = odp(
        styles,
        r#"<draw:rect><text:p><text:span text:style-name="S">one</text:span></text:p></draw:rect>"#,
    );
    let (_, report) = deck_of(&input);
    assert!(
        report
            .findings()
            .iter()
            .any(|f| format!("{:?}", f.reason).contains("}font-name"))
    );
}

#[test]
fn gradient_angles_with_explicit_radian_units_keep_their_orientation() {
    let styles = r##"<draw:gradient draw:name="G" draw:style="linear" draw:start-color="#000000" draw:end-color="#ffffff" draw:angle="1.5707963267948966rad"/><style:style style:name="R" style:family="graphic"><style:graphic-properties draw:fill="gradient" draw:fill-gradient-name="G"/></style:style>"##;
    let (deck, _) = deck_of(&odp(
        styles,
        r#"<draw:rect draw:style-name="R" svg:width="1cm" svg:height="1cm"/>"#,
    ));
    assert!(matches!(deck.slides[0].shapes[0].fill,Fill::Gradient{angle,..} if angle==0));
}

#[test]
fn forward_page_links_use_internal_slide_relationships_and_keep_page_names() {
    use crate::shared::odf::package::{self, Kind};
    let page = r##"<draw:page draw:name="Home"><draw:a xlink:href="#Budget"><draw:rect svg:width="2cm" svg:height="2cm"><text:p><text:a xlink:href="#Budget">Open</text:a></text:p></draw:rect></draw:a></draw:page><draw:page draw:name="Budget"/>"##;
    let input = package::sample(Kind::Presentation, "", page);
    let (deck, _) = deck_of(&input);
    let s = &deck.slides[0].shapes[0];
    assert_eq!(s.click, Some(Link::Slide(1)));
    assert_eq!(
        s.text.as_ref().unwrap().paragraphs[0].runs[0].props.link,
        Some(Link::Slide(1))
    );
    let converted = convert(&input, FileFormat::Pptx, &Options::new()).unwrap();
    let result = litchi_opc::OpcPackage::from_bytes(&converted.output, Default::default()).unwrap();
    let mut names = Vec::new();
    for part in result
        .try_iter_parts()
        .map(|p| p.unwrap())
        .filter(|p| p.partname().as_str().starts_with("/ppt/slides/slide"))
    {
        let xml = roxmltree::Document::parse(std::str::from_utf8(part.blob()).unwrap()).unwrap();
        names.push(
            xml.descendants()
                .find(|n| n.tag_name().name() == "cSld")
                .unwrap()
                .attribute("name")
                .unwrap()
                .to_owned(),
        );
    }
    names.sort();
    assert_eq!(names, ["Budget", "Home"]);
}

#[test]
fn unresolved_page_links_report_loss_instead_of_creating_external_urls() {
    let input = odp(
        "",
        r##"<draw:rect><text:p><text:a xlink:href="#absent">Missing</text:a></text:p></draw:rect>"##,
    );
    let (deck, report) = deck_of(&input);
    assert!(
        report
            .findings_in(crate::Category::Hyperlinks)
            .next()
            .is_some()
    );
    assert!(
        deck.slides[0].shapes[0].text.as_ref().unwrap().paragraphs[0].runs[0]
            .props
            .link
            .is_none()
    );
}

#[test]
fn group_dimensions_line_type_and_notes_stacking_remain_unmapped() {
    for (page, attr) in [
        (
            r#"<draw:g svg:width="2cm" svg:height="3cm"><draw:rect svg:x="1cm" svg:y="1cm" svg:width="1cm" svg:height="1cm"/></draw:g>"#,
            "}width",
        ),
        (
            r#"<draw:line draw:type="curve" svg:x1="0cm" svg:x2="3cm" svg:y1="0cm" svg:y2="1cm"/>"#,
            "}type",
        ),
        (
            r#"<presentation:notes draw:z-index="2"><draw:frame presentation:class="notes"><draw:text-box><text:p>hint</text:p></draw:text-box></draw:frame></presentation:notes>"#,
            "}z-index",
        ),
    ] {
        let (_, report) = deck_of(&odp("", page));
        assert!(report.findings().iter().any(|f|matches!(&f.reason,crate::Reason::UnmappedOdf{attribute:Some(a),..} if a.ends_with(attr))),"{report:?}");
    }
}

#[test]
fn slide_names_keep_xml_characters_and_significant_whitespace() {
    use crate::shared::odf::package::{self, Kind};
    let input = package::sample(
        Kind::Presentation,
        "",
        r#"<draw:page draw:name="A &amp; B &lt;&quot;Q&quot;&gt;&#9;C&#10;D"/>"#,
    );
    let converted = convert(&input, FileFormat::Pptx, &Options::new()).unwrap();
    let package =
        litchi_opc::OpcPackage::from_bytes(&converted.output, Default::default()).unwrap();
    let slide = package
        .get_part(&litchi_opc::PackURI::new("/ppt/slides/slide1.xml").unwrap())
        .unwrap();
    let xml = roxmltree::Document::parse(std::str::from_utf8(slide.blob()).unwrap()).unwrap();
    let data = xml
        .root_element()
        .children()
        .find(|n| n.tag_name().name() == "cSld")
        .unwrap();
    assert_eq!(data.attribute("name"), Some("A & B <\"Q\">\tC\nD"));
}

#[test]
fn unresolved_embedded_chart_addresses_are_not_consumed() {
    use litchi_odf_common::namespace::{CHARTNS, OFFICENS, TABLENS, TEXTNS};
    for missing in [
        "cell-range-address",
        "label-cell-address",
        "values-cell-range-address",
    ] {
        let address = |key| if missing == key { "T.A9" } else { "T.A1" };
        let xml = format!(
            r#"<chart:chart xmlns:chart="{CHARTNS}" xmlns:table="{TABLENS}" xmlns:office="{OFFICENS}" xmlns:text="{TEXTNS}" chart:class="chart:bar">
        <chart:categories table:cell-range-address="{}"/>
        <chart:series chart:label-cell-address="{}" chart:values-cell-range-address="{}"/>
        <table:table table:name="T"><table:table-row><table:table-cell office:value="1"><text:p>1</text:p></table:table-cell></table:table-row></table:table></chart:chart>"#,
            address("cell-range-address"),
            address("label-cell-address"),
            address("values-cell-range-address")
        );
        let options = Options::new();
        let mut rec = Recorder::new(&options);
        chart::read(&xml, &Default::default(), &mut rec).unwrap();
        let report = rec.finish(()).report;
        assert!(report.findings().iter().any(|f|matches!(&f.reason,crate::Reason::UnmappedOdf{attribute:Some(key),..}if key.ends_with(missing))),"{missing}: {report:?}");
    }
}

#[test]
fn ordinary_impress_whitespace_collapses_across_styled_runs_only() {
    use crate::shared::odf::package::{Kind, sample};
    for (paragraph, expected) in [
        ("  Amount\n\t  Due", "Amount Due"),
        ("A <text:span>  B</text:span> C", "A B C"),
        ("A<text:span>\t</text:span>   B", "A B"),
        ("A<text:s text:c=\"3\"/>B<text:tab/>C", "A   B\tC"),
        ("<text:s/>  A\u{a0}\u{a0}B", "  A\u{a0}\u{a0}B"),
    ] {
        let body = format!(
            r#"<draw:page draw:name="S"><draw:frame svg:x="1cm" svg:y="1cm" svg:width="8cm" svg:height="2cm"><draw:text-box><text:p>{paragraph}</text:p></draw:text-box></draw:frame></draw:page>"#
        );
        let (deck, _) = deck_of(&sample(Kind::Presentation, "", &body));
        assert_eq!(
            deck.slides[0].shapes[0].text.as_ref().unwrap().text(),
            expected
        );
    }
}

#[test]
fn missing_impress_paint_is_a_shape_finding_even_for_empty_rectangles() {
    for text in ["", "<text:p>Label</text:p>"] {
        let src = odp(
            "",
            &format!(
                r#"<draw:rect svg:x="1cm" svg:y="2cm" svg:width="5cm" svg:height="2cm">{text}</draw:rect>"#
            ),
        );
        let result = convert(&src, FileFormat::Pptx, &Options::new()).unwrap();
        assert!(
            result
                .report
                .findings_in(crate::Category::Shapes)
                .any(|f| f.reason == crate::Reason::Approximated)
        );
    }
}

#[test]
fn a_rectangular_table_merge_requires_a_layout_finding() {
    let cell = r#"<table:table-cell><text:p>C2</text:p></table:table-cell>"#;
    let page = format!(
        r#"<draw:frame svg:x="1cm" svg:y="2cm" svg:width="9cm" svg:height="3cm"><table:table><table:table-column table:number-columns-repeated="3"/><table:table-row><table:table-cell table:number-rows-spanned="2" table:number-columns-spanned="2"/><table:covered-table-cell/>{cell}</table:table-row><table:table-row><table:covered-table-cell/><table:covered-table-cell/>{cell}</table:table-row></table:table></draw:frame>"#
    );
    let (_, report) = deck_of(&odp("", &page));
    assert!(
        report
            .findings_in(crate::Category::Tables)
            .any(|f| f.reason == crate::Reason::NotRepresentable)
    );
}

#[test]
fn mapped_text_frames_still_require_a_verified_rendering() {
    let input = odp(
        "",
        r#"<draw:frame svg:x="1cm" svg:y="2cm" svg:width="10cm" svg:height="2cm"><draw:text-box><text:p>Unverified dimensions</text:p></draw:text-box></draw:frame>"#,
    );
    let strict = Options::new().on_loss(crate::OnLoss::Fail);
    assert!(matches!(
        convert(&input, FileFormat::Pptx, &strict),
        Err(crate::Error::LossRefused { .. })
    ));
    assert!(
        convert(&input, FileFormat::Pptx, &Options::new())
            .unwrap()
            .report
            .findings_in(crate::Category::Shapes)
            .next()
            .is_some()
    );
}

#[test]
fn page_diagnostics_bind_each_background_and_master_independently() {
    use crate::shared::odf::package::{Kind, StylesXml, sample_with_styles};
    let styles = StylesXml {
        automatic_styles:r#"<style:page-layout style:name="L"><style:page-layout-properties fo:page-width="25cm" fo:page-height="18cm"/></style:page-layout>"#.into(),
        master_styles:r#"<style:master-page style:name="M" style:page-layout-name="L"/>"#.into(),
        ..Default::default()
    };
    let auto = r##"<style:style style:name="Blue" style:family="drawing-page"><style:drawing-page-properties draw:fill="solid" draw:fill-color="#1455aa"/></style:style>"##;
    let pages = r#"<draw:page draw:name="First" draw:master-page-name="M" draw:style-name="Blue"/><draw:page draw:name="Last" draw:master-page-name="M" draw:style-name="Blue"/>"#;
    let options = Options::new().on_loss(crate::OnLoss::Fail);
    for (from, to, success) in [
        ("Last", "Last", true),
        ("Last", "First", false),
        ("Blue", "Other", false),
    ] {
        let bytes = sample_with_styles(Kind::Presentation, auto, &pages.replace(from, to), &styles);
        let result = super::read(&bytes, FileFormat::Pptx, &mut Recorder::new(&options));
        assert_eq!(result.is_ok(), success, "{:?}", result.err());
    }
}

#[test]
fn printed_canvas_binds_geometry_to_an_explicit_paint_style() {
    use crate::shared::odf::package::{Kind, StylesXml, sample_with_styles};
    let styles = StylesXml {
        automatic_styles:r#"<style:page-layout style:name="L"><style:page-layout-properties fo:page-width="25cm" fo:page-height="18cm"/></style:page-layout>"#.into(),
        master_styles:r#"<style:master-page style:name="M" style:page-layout-name="L"/>"#.into(),
        ..Default::default()
    };
    let auto = r##"<style:style style:name="Bg" style:family="drawing-page"><style:drawing-page-properties draw:fill="solid" draw:fill-color="#ffffff"/></style:style>
        <style:style style:name="Ink" style:family="graphic"><style:graphic-properties draw:fill="solid" draw:fill-color="#4488aa" draw:stroke="solid" svg:stroke-color="#225566" svg:stroke-width="0.03cm"/></style:style>"##;
    let body = r#"<draw:page draw:name="Budget" draw:master-page-name="M" draw:style-name="Bg">
        <draw:custom-shape draw:style-name="Ink" svg:x="2cm" svg:y="11cm" svg:width="6cm" svg:height="3cm">
        <draw:enhanced-geometry draw:type="rectangle"/></draw:custom-shape></draw:page>"#;
    let options = Options::new().on_loss(crate::OnLoss::Fail);
    let input = sample_with_styles(Kind::Presentation, auto, body, &styles);
    assert!(
        matches!(convert(&input,FileFormat::Pptx,&options),Err(crate::Error::LossRefused{finding}) if matches!(finding.reason,crate::Reason::IndependentSourceVerificationUnavailable{..}))
    );
    let source = super::read(&input, FileFormat::Pptx, &mut Recorder::new(&options)).unwrap();
    let bounds = source.deck.slides[0].shapes[0].xfrm.unwrap();
    assert_eq!((bounds.cx, bounds.cy), (2_160_360, 1_080_360));
    for (from, to) in [("rectangle", "ellipse"), ("Ink", "Bg"), ("6cm", "26cm")] {
        let changed =
            sample_with_styles(Kind::Presentation, auto, &body.replace(from, to), &styles);
        assert!(matches!(
            super::read(&changed, FileFormat::Pptx, &mut Recorder::new(&options)),
            Err(crate::Error::LossRefused { .. })
        ));
    }
}
