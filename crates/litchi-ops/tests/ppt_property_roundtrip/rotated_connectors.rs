//! Attached connectors with a rotation follow their shapes and never prevent
//! an edit of them.
use super::{Code, props, set, wire_entries};
use litchi_ops::batch::{Options, Unsupported};
use litchi_ops::{BatchItem, BatchMode, File, Props};

pub(super) const LINK: &str = "/slide[1]/connector[1]";
/// A native unit is an eighth of a point.
pub(super) const UNIT: f64 = 0.125;

pub(super) fn add(
    parent: &str,
    kind: &'static str,
    values: &[(&'static str, String)],
) -> BatchItem<'static> {
    let mut item = BatchItem::new("add");
    item.parent = Some(parent.to_owned().into());
    item.kind = Some(kind.into());
    item.props = Some(Props::from_wire(values.iter().cloned()));
    item
}

pub(super) fn frame(x: f64, y: f64, width: f64, height: f64) -> Vec<(&'static str, String)> {
    [("x", x), ("y", y), ("width", width), ("height", height)]
        .map(|(key, value)| (key, format!("{value}pt")))
        .into()
}

fn points(value: &str) -> f64 {
    for (unit, scale) in [
        ("pt", 1.),
        ("cm", 72. / 2.54),
        ("in", 72.),
        ("emu", 1. / 12700.),
    ] {
        if let Some(number) = value.strip_suffix(unit) {
            return number.parse::<f64>().unwrap() * scale;
        }
    }
    panic!("{value}")
}

/// The drawn ends of a connector.
pub(super) fn ends(file: &File) -> [[f64; 2]; 2] {
    let line = props(file, LINK);
    let [x, y, width, height] = ["x", "y", "width", "height"].map(|key| points(&line[key]));
    let flag = |key: &str| {
        if line.get(key).is_some_and(|v| v == "true") {
            -1.
        } else {
            1.
        }
    };
    let half = [width / 2. * flag("flipH"), height / 2. * flag("flipV")];
    let angle = line
        .get("rotation")
        .map_or(0., |v| v.parse::<f64>().unwrap());
    let (sin, cos) = angle.to_radians().sin_cos();
    let turned = [half[0] * cos - half[1] * sin, half[0] * sin + half[1] * cos];
    [-1., 1.].map(|side| {
        [
            x + width / 2. + side * turned[0],
            y + height / 2. + side * turned[1],
        ]
    })
}

fn assert_joined(file: &File, sites: [[f64; 2]; 2], context: &str) {
    for (end, site) in ends(file).into_iter().zip(sites) {
        let distance = (end[0] - site[0]).hypot(end[1] - site[1]);
        assert!(distance <= UNIT + 0.002, "{context}: {end:?} {site:?}");
    }
}

const ANGLES: [&str; 14] = [
    "0", "10", "44.9", "45", "60", "90", "134", "135", "180", "200", "225", "270", "300", "315",
];

/// Two shapes of 40 by 20 points and a connector from the right edge of the
/// first to the left edge of the second.
fn joined(shape: &'static str, angle: &str, x: f64, y: f64) -> File {
    let mut link = vec![
        ("from", "/slide[1]/shape[1]".to_owned()),
        ("to", "/slide[1]/shape[2]".to_owned()),
        ("shape", shape.to_owned()),
        ("fromSide", "right".to_owned()),
        ("toSide", "left".to_owned()),
    ];
    if angle != "0" {
        link.push(("rotation", angle.to_owned()));
    }
    let file = litchi_ops::create(litchi_core::FileFormat::Ppt).unwrap();
    let shapes = [
        add("/", "slide", &[]),
        add("/slide[1]", "shape", &frame(20., 10., 40., 20.)),
        add("/slide[1]", "shape", &frame(x, y, 40., 20.)),
    ];
    let file = file.batch(shapes, BatchMode::Atomic).unwrap().into_file();
    // By itself, and in a group with another line.
    let one = add("/slide[1]", "connector", &link);
    let alone = file.apply(&one).unwrap().into_file();
    let two = [one, add("/slide[1]", "connector", &[])];
    let grouped = file.batch(two, BatchMode::Atomic).unwrap().into_file();
    assert_eq!(
        props(&alone, LINK),
        props(&grouped, LINK),
        "{shape} {angle}"
    );
    alone
}

#[test]
fn rotated_connectors_reach_their_sites_and_follow_every_move() {
    for shape in ["straight", "elbow", "curve"] {
        for angle in ANGLES {
            // Odd and even differences between the width and the height.
            for step in 0..4 {
                let (dx, dy) = (f64::from(step % 2) * UNIT, f64::from(step / 2) * UNIT);
                let file = joined(shape, angle, 200. + dx, 60. + dy);
                let context = format!("{shape} {angle} {step}");
                let site = [200. + dx, 70. + dy];
                assert_joined(&file, [[60., 20.], site], &context);
                let x = 240. + 3. * UNIT;
                let moved = set(&file, "/slide[1]/shape[2]", &[&format!("x={x}pt")]);
                assert_joined(&moved, [[60., 20.], [x, site[1]]], &context);
                let sized = set(&moved, "/slide[1]/shape[1]", &["width=50.125pt"]);
                assert_joined(&sized, [[70.125, 20.], [x, site[1]]], &context);
            }
        }
    }
}

#[test]
fn a_group_can_move_with_a_rotated_connector_attached() {
    let source = super::open(super::VISUAL);
    for angle in ["30", "45", "90", "270"] {
        let link = [
            ("from", "/slide[5]/group[1]/shape[1]".to_owned()),
            ("to", "/slide[5]/group[1]/shape[2]".to_owned()),
            ("rotation", angle.to_owned()),
        ];
        let file = source.apply(add("/slide[5]", "connector", &link)).unwrap();
        for request in [
            "x=1cm",
            "x=1.01cm",
            "width=12.7cm",
            "height=7.77cm",
            "y=33.125pt",
        ] {
            let moved = set(file.file(), "/slide[5]/group[1]", &[request]);
            let line = props(&moved, "/slide[5]/connector[1]");
            assert!(line.contains_key("startShape") && line.contains_key("endShape"));
            assert_eq!(line["rotation"], angle);
        }
    }
}

#[test]
fn refusals_on_attached_connectors_name_the_property() {
    let file = joined("elbow", "90", 200., 60.);
    let warn = Options::new().unsupported(Unsupported::Warn);
    let mirrored = props(&file, LINK).get("flipV").is_some_and(|v| v == "true");
    for (key, value) in [
        ("rotation", "30"),
        ("ROTATION", "30"),
        ("flipV", if mirrored { "false" } else { "true" }),
    ] {
        let mut item = BatchItem::new("set");
        item.path = Some(LINK.into());
        item.props = Some(Props::from_wire([(key, value), ("color", "#AABBCC")]));
        let error = file.apply(&item).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty, "{key}: {error}");
        assert_eq!(error.property_wire(), Some(key));
        let change = file.apply_with(&item, &warn).unwrap();
        assert_eq!(change.value().warnings[0].property_wire(), Some(key));
        assert_eq!(props(change.file(), LINK)["color"], "#AABBCC");
    }
    let moved = set(&file, LINK, &["color=#112233", "zorder=1"]);
    let line = props(&moved, LINK);
    assert_eq!(line["color"], "#112233");
    assert_eq!(line["zorder"], "1");
    let before = props(&file, LINK);
    for key in ["startShape", "endShape", "startIdx", "endIdx"] {
        assert_eq!(line[key], before[key]);
    }
}

#[test]
fn sites_have_the_numbers_and_places_of_pptx() {
    // The top point of a triangle moves with its adjustment. The slanted
    // side of a right triangle faces right.
    for (geometry, side, index, at) in [
        ("triangle", "top", "0", [220., 60.]),
        ("triangle", "left", "1", [210., 70.]),
        ("triangle", "right", "5", [230., 70.]),
        ("rtTriangle", "right", "5", [220., 70.]),
        ("rtTriangle", "left", "1", [200., 70.]),
        ("ellipse", "right", "6", [240., 70.]),
        ("diamond", "right", "3", [240., 70.]),
    ] {
        let mut file = joined("straight", "0", 200., 60.);
        file = set(
            &file,
            "/slide[1]/shape[2]",
            &[&format!("geometry={geometry}")],
        );
        let file = set(&file, LINK, &[&format!("toSide={side}")]);
        let line = props(&file, LINK);
        assert_eq!(line["endIdx"], index, "{geometry} {side}");
        assert_joined(&file, [[60., 20.], at], &format!("{geometry} {side}"));
    }
}
