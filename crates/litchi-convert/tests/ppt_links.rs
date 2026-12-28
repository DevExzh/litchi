//! Click targets on slide drawings and UTF-16 ranges through binary PowerPoint.

#![cfg(feature = "slide")]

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
    let group = shape(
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
    let table = shape(
        4,
        ShapeKind::Table(Table {
            columns: vec![2_540_000],
            rows: vec![(381_000, vec![cell])],
        }),
        Link::PreviousSlide,
    );
    let shapes = round_trip(&source(vec![group, table]));
    let mut seen = 0;
    for shape in shapes {
        match shape.kind {
            ShapeKind::Table(table) => {
                assert_eq!(shape.click, Some(Link::PreviousSlide));
                check_text(&table.rows[0].1[0].text, "Open", Link::NextSlide);
                seen |= 1;
            },
            ShapeKind::Group { children, .. } => {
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
