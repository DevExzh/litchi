//! Click targets on slide drawings and UTF-16 ranges through binary PowerPoint.

#![cfg(feature = "slide")]
#[path = "ppt_links/navigation.rs"]
mod navigation;

use litchi_convert::{FileFormat, Options, convert};
use litchi_pptx::authoring::{
    self, Cell, Deck, Link, Shape, ShapeKind, Slide, Table, TextBody, Xfrm,
};

fn shape(id: u32, kind: ShapeKind, click: Link) -> Shape {
    let mut shape = Shape::new(id, kind);
    shape.xfrm = Some(Xfrm {
        x: 127_000,
        y: i64::from(id) * 508_000,
        cx: 2_540_000,
        cy: 381_000,
        ..Xfrm::default()
    });
    shape.click = Some(click);
    shape
}

fn linked(label: &str, link: Link) -> TextBody {
    let mut text = TextBody::plain(label);
    text.paragraphs.last_mut().unwrap().runs[0].props.link = Some(link);
    text
}

fn source(shapes: Vec<Shape>) -> Vec<u8> {
    let deck = Deck {
        width: 9_144_000,
        height: 6_858_000,
        slides: vec![Slide::new(shapes), Slide::default(), Slide::default()],
        ..Deck::default()
    };
    authoring::write(&deck).unwrap().to_bytes().unwrap()
}

fn round_trip(bytes: &[u8]) -> Vec<Shape> {
    let ppt = convert(bytes, FileFormat::Ppt, &Options::new()).unwrap();
    let back = convert(&ppt.output, FileFormat::Pptx, &Options::new()).unwrap();
    let package = litchi_pptx::Package::from_bytes(&back.output).unwrap();
    authoring::read(&package).unwrap().slides.remove(0).shapes
}

fn check_text(body: &TextBody, label: &str, target: Link) {
    let links: Vec<_> = body
        .paragraphs
        .iter()
        .flat_map(|p| &p.runs)
        .filter_map(|r| Some((r.text.as_str(), r.props.link.as_ref()?)))
        .collect();
    assert_eq!(links, [(label, &target)]);
}

#[test]
fn shape_and_run_actions_have_independent_targets() {
    let web = Link::Url("https://example.org/box".into());
    let mail = Link::Url("mailto:links@example.org".into());
    let mut box_shape = shape(2, ShapeKind::Shape { text_box: true }, web.clone());
    let mut body = linked("🦀\nMail", mail.clone());
    body.paragraphs[1].runs.push(
        TextBody::plain(" alone")
            .paragraphs
            .remove(0)
            .runs
            .remove(0),
    );
    box_shape.text = Some(body);
    let mut title = shape(3, ShapeKind::Shape { text_box: true }, Link::NextSlide);
    title.placeholder = Some(authoring::Placeholder {
        kind: authoring::PlaceholderKind::Title,
        index: 0,
    });
    title.text = Some(linked("Go", Link::Slide(2)));
    let shapes = round_trip(&source(vec![box_shape, title]));
    assert_eq!(shapes[0].click, Some(web));
    check_text(shapes[0].text.as_ref().unwrap(), "Mail", mail);
    assert_eq!(shapes[1].click, Some(Link::NextSlide));
    check_text(shapes[1].text.as_ref().unwrap(), "Go", Link::Slide(2));
}

#[test]
fn grouped_text_and_table_cell_actions_stay_on_their_owners() {
    let file = Link::Url("file:///C:/test.pdf".into());
    let mut child = shape(3, ShapeKind::Shape { text_box: true }, Link::Slide(2));
    child.text = Some(linked("PDF", file.clone()));
    let mut group = shape(
        2,
        ShapeKind::Group {
            children: vec![child],
            child: (0, 0, 3_000_000, 2_000_000),
        },
        Link::FirstSlide,
    );
    let cell = Cell {
        grid_span: 1,
        row_span: 1,
        text: linked("Open", Link::NextSlide),
        ..Cell::default()
    };
    let mut table = shape(
        4,
        ShapeKind::Table(Table {
            columns: vec![2_540_000],
            rows: vec![(381_000, vec![cell])],
        }),
        Link::PreviousSlide,
    );
    group.description = Some("Grouped links".into());
    table.name = Some("Destinations".into());
    let shapes = round_trip(&source(vec![group, table]));
    let mut seen = 0;
    for shape in shapes {
        match shape.kind {
            ShapeKind::Table(table) => {
                assert_eq!(shape.name.as_deref(), Some("Destinations"));
                assert_eq!(shape.click, Some(Link::PreviousSlide));
                check_text(&table.rows[0].1[0].text, "Open", Link::NextSlide);
                seen |= 1;
            },
            ShapeKind::Group { children, .. } => {
                assert_eq!(shape.description.as_deref(), Some("Grouped links"));
                assert_eq!(shape.click, Some(Link::FirstSlide));
                assert_eq!(children[0].click, Some(Link::Slide(2)));
                check_text(children[0].text.as_ref().unwrap(), "PDF", file.clone());
                seen |= 2;
            },
            _ => {},
        }
    }
    assert_eq!(seen, 3);
}

#[test]
fn screen_tips_are_bound_to_the_specific_drawing_and_text_run() {
    use authoring::{ClickSite, MediaAssets};
    let link = Link::Url("https://example.org/".into());
    let mut drawing = shape(2, ShapeKind::Shape { text_box: true }, link.clone());
    drawing.name = Some("Reference".into());
    drawing.description = Some("Notes & links".into());
    drawing.hidden = true;
    let xfrm = drawing.xfrm.as_mut().unwrap();
    xfrm.rotation = 90 * 60_000;
    xfrm.flip_h = true;
    drawing.text = Some(linked("First\nSecond", link));
    let mut tips = std::collections::HashMap::new();
    let site = ClickSite::shape(0, drawing.id);
    tips.insert(site, "Box & more".into());
    tips.insert(
        ClickSite {
            run: Some((1, 0)),
            ..site
        },
        "Open".into(),
    );
    let deck = Deck {
        width: 9_144_000,
        height: 6_858_000,
        slides: vec![Slide::new(vec![drawing])],
        ..Deck::default()
    };
    let mut bytes = Vec::new();
    authoring::assemble_with_tips(deck, MediaAssets::default(), tips)
        .unwrap()
        .write_to(&mut bytes)
        .unwrap();
    let ppt = convert(&bytes, FileFormat::Ppt, &Options::new()).unwrap();
    let back = convert(&ppt.output, FileFormat::Pptx, &Options::new()).unwrap();
    let package = litchi_pptx::Package::from_bytes(&back.output).unwrap();
    let mut shared = authoring::DrawingActions::default();
    let deck =
        authoring::read_for_conversion(&package, &mut MediaAssets::default(), &mut shared).unwrap();
    let drawing = &deck.slides[0].shapes[0];
    assert_eq!(drawing.name.as_deref(), Some("Reference"));
    assert_eq!(drawing.description.as_deref(), Some("Notes & links"));
    assert!(drawing.hidden);
    let xfrm = drawing.xfrm.unwrap();
    assert_eq!(xfrm.rotation, 90 * 60_000);
    assert!(xfrm.flip_h);
    let site = ClickSite::shape(0, 0);
    assert_eq!(shared.screen_tips.len(), 2);
    assert_eq!(shared.screen_tips[&site], "Box & more");
    assert_eq!(
        shared.screen_tips[&ClickSite {
            run: Some((1, 0)),
            ..site
        }],
        "Open"
    );
}

#[test]
fn a_lost_group_property_has_a_name_and_strict_mode_refuses() {
    use litchi_convert::{Error, OnLoss, Reason};
    let mut group = shape(
        2,
        ShapeKind::Group {
            children: vec![shape(
                3,
                ShapeKind::Shape { text_box: false },
                Link::NextSlide,
            )],
            child: (0, 0, 3_000_000, 2_000_000),
        },
        Link::FirstSlide,
    );
    group.description = Some("A group".into());
    group.xfrm.as_mut().unwrap().flip_h = true;
    let bytes = source(vec![group]);
    let result = convert(&bytes, FileFormat::Ppt, &Options::new()).unwrap();
    for expected in [
        "PowerPoint may discard the group hyperlink on save",
        "group horizontal flip",
    ] {
        assert!(
            result.report.findings().iter().any(
                |f| matches!(&f.reason, Reason::UnmappedSourceItem {name} if name.starts_with(expected))
            ),
            "{expected}"
        );
    }
    assert!(matches!(
        convert(
            &bytes,
            FileFormat::Ppt,
            &Options::new().on_loss(OnLoss::Fail)
        ),
        Err(Error::LossRefused { .. })
    ));
}

#[test]
fn slide_list_placeholder_links_survive_both_conversions() {
    let ppt = include_bytes!("../../../test-data/poi/test-data/slideshow/WithLinks.ppt");
    let pptx = convert(ppt, FileFormat::Pptx, &Options::new()).unwrap();
    let shapes = round_trip(&pptx.output);
    let links: Vec<_> = shapes
        .iter()
        .filter_map(|s| s.text.as_ref())
        .flat_map(|t| &t.paragraphs)
        .flat_map(|p| &p.runs)
        .filter_map(|r| r.props.link.as_ref())
        .collect();
    assert!(links.contains(&&Link::Url("http://jakarta.apache.org/poi/".into())));
    assert!(links.contains(&&Link::Url("http://slashdot.org/".into())));
}

#[test]
fn empty_and_covered_cells_report_their_unwritable_links() {
    use litchi_convert::Reason;
    let cell = |text: &str, grid_span| Cell {
        text: linked(text, Link::NextSlide),
        grid_span,
        row_span: 1,
        ..Cell::default()
    };
    let table = shape(
        2,
        ShapeKind::Table(Table {
            columns: vec![762_000; 3],
            rows: vec![(
                381_000,
                vec![cell("", 1), cell("One", 2), cell("Covered", 0)],
            )],
        }),
        Link::FirstSlide,
    );
    let bytes = source(vec![table]);
    let result = convert(&bytes, FileFormat::Ppt, &Options::new()).unwrap();
    for expected in ["empty table cell hyperlink", "omitted table cell hyperlink"] {
        assert!(
            result.report.findings().iter().any(
                |f| matches!(&f.reason, Reason::UnmappedSourceItem {name} if name.starts_with(expected))
            ),
            "{expected}"
        );
    }
}

#[test]
fn no_shape_is_a_neutral_text_warp() {
    use authoring::{TextPreset, TextWarp};
    use litchi_convert::Category;
    for (preset, expected) in [(TextPreset::NoShape, 0), (TextPreset::ArchUp, 1)] {
        let mut s = shape(2, ShapeKind::Shape { text_box: true }, Link::NextSlide);
        let mut body = TextBody::plain("Go");
        body.props.warp = Some(TextWarp {
            preset,
            adjustments: [None, None],
        });
        s.text = Some(body);
        let result = convert(&source(vec![s]), FileFormat::Ppt, &Options::new()).unwrap();
        let losses = result
            .report
            .findings_in(Category::Shapes)
            .filter(|f| f.to_string().contains("text warp"))
            .count();
        assert_eq!(losses, expected, "{preset:?}");
        assert_eq!(result.report.converted(Category::Hyperlinks), 1);
    }
}
