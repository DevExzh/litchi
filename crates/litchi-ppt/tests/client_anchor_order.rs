//! The 16-byte client anchor field order of the files Microsoft PowerPoint
//! writes: left, top, right, bottom.

use litchi_ppt::Package;
use litchi_ppt::shapes::ShapeEnum;

fn fixture(name: &str) -> std::path::PathBuf {
    std::path::PathBuf::from(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/govdocs1/ppt")
        .join(name)
}

fn find<'a>(shapes: &'a [ShapeEnum<'static>], id: u32) -> Option<&'a ShapeEnum<'static>> {
    shapes.iter().find_map(|shape| {
        if shape.id() == id {
            return Some(shape);
        }
        match shape {
            ShapeEnum::Group(group) => find(group.children(), id),
            _ => None,
        }
    })
}

#[test]
fn powerpoint_16_byte_client_anchors_read_left_first() {
    let package = Package::open(fixture("498968.ppt")).unwrap();
    let presentation = package.presentation().unwrap();
    // Read top first, both anchors would put the top below the bottom.
    let mut found = Vec::new();
    for slide in presentation.slides().unwrap() {
        let shapes = slide.shapes().unwrap();
        for id in [4207, 4209] {
            if let Some(shape) = find(shapes, id) {
                found.push((id, shape_bounds(shape)));
            }
        }
    }
    // (left, top, width, height) in master units.
    assert_eq!(
        found,
        vec![
            (4207, (22121, 2746, 13112, 12599)),
            (4209, (28944, 6912, 3936, 2746)),
        ]
    );
    assert!(presentation.collect_tolerance_report().unwrap().is_clean());
}

#[test]
fn a_16_byte_client_anchor_round_trips_left_first() {
    let anchor = litchi_ppt::Anchor::full(10, 20, 30, 40).unwrap();
    let bytes = anchor.to_bytes();
    let fields: Vec<i32> = bytes[8..]
        .chunks_exact(4)
        .map(|chunk| i32::from_le_bytes(chunk.try_into().unwrap()))
        .collect();
    assert_eq!(fields, [10, 20, 30, 40]);
    let parsed =
        litchi_ppt::Anchor::parse(&bytes, &litchi_ppt::client_anchor::Limits::default()).unwrap();
    assert_eq!(parsed, anchor);
}

fn shape_bounds(shape: &ShapeEnum<'static>) -> (i32, i32, i32, i32) {
    use litchi_ppt::Shape as _;
    match shape {
        ShapeEnum::TextBox(shape) => shape.bounds(),
        ShapeEnum::Placeholder(shape) => shape.bounds(),
        ShapeEnum::AutoShape(shape) => shape.bounds(),
        ShapeEnum::Picture(shape) => shape.bounds(),
        ShapeEnum::Table(table) => (table.left(), table.top(), table.width(), table.height()),
        ShapeEnum::Group(group) => (group.left(), group.top(), group.width(), group.height()),
        ShapeEnum::Line(_) => (0, 0, 0, 0),
    }
}
