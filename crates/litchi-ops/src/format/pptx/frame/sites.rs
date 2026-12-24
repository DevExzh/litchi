//! Connection sites in preset list order. Coordinates are relative to the
//! centre in units of half the drawing width and height.
use super::Handle;
use super::placement::{Point, center, orient};
use litchi_pptx::shape::{
    Bounds, Shape,
    appearance::{Appearance, Attribute},
};

mod custom;
use std::f64::consts::FRAC_1_SQRT_2 as D;
static RECT: [Point; 4] = [[0., -1.], [-1., 0.], [0., 1.], [1., 0.]];
static SNIPPED: [Point; 4] = [[1., 0.], [0., 1.], [-1., 0.], [0., -1.]];
static ELLIPSE: [Point; 8] = [
    [0., -1.],
    [-D, -D],
    [-1., 0.],
    [-D, D],
    [0., 1.],
    [D, D],
    [1., 0.],
    [D, -D],
];
static RIGHT_TRIANGLE: [Point; 6] = [
    [-1., -1.],
    [-1., 0.],
    [-1., 1.],
    [0., 1.],
    [1., 1.],
    [0., 0.],
];

pub(super) fn facing([x, y]: Point, other: Point) -> Point {
    let (dx, dy) = (other[0] - x, other[1] - y);
    if dx.abs() >= dy.abs() {
        [dx.signum(), 0.]
    } else {
        [0., dy.signum()]
    }
}

pub(super) fn point(
    handle: &Handle,
    b: Bounds,
    other: Point,
    index: Option<u32>,
    side: Option<&str>,
) -> Option<(Point, u32)> {
    let mid = center(b);
    let direction = match side {
        Some("top") => RECT[0],
        Some("left") => RECT[1],
        Some("bottom") => RECT[2],
        Some("right") => RECT[3],
        Some("center") => return Some((mid, 0)),
        _ => facing(mid, other),
    };
    let shape = handle.view();
    let transform = shape.transform().ok().flatten();
    let custom;
    let triangle;
    let mut right_triangle = false;
    let picture = matches!(shape, Shape::Picture(_));
    let sites: &[Point] = if picture || matches!(shape, Shape::Auto(_)) {
        let appearance = Appearance::of_shape(shape).ok()?;
        // A picture without a geometry of its own is a plain rectangle.
        match appearance
            .geometry
            .as_deref()
            .or(picture.then_some("rect"))?
        {
            "rect"
            | "roundRect"
            | "round1Rect"
            | "diamond"
            | "flowChartProcess"
            | "flowChartDecision"
            | "flowChartTerminator" => &RECT,
            "snip2SameRect" | "snip2DiagRect" | "snipRoundRect" | "snip1Rect"
            | "round2SameRect" | "round2DiagRect" => &SNIPPED,
            "ellipse" | "donut" | "flowChartConnector" => &ELLIPSE,
            "rtTriangle" => {
                right_triangle = true;
                &RIGHT_TRIANGLE
            },
            "triangle" => {
                let mut apex = 0.;
                for attr in &appearance.attributes {
                    if let Attribute::Adjustments(values) = attr {
                        for (name, formula) in values {
                            if name == "adj" {
                                apex = formula
                                    .strip_prefix("val ")?
                                    .parse::<i32>()
                                    .ok()?
                                    .clamp(0, 100000) as f64
                                    / 50000.
                                    - 1.;
                            }
                        }
                    }
                }
                triangle = [
                    [apex, -1.],
                    [(apex - 1.) * 0.5, 0.],
                    [-1., 1.],
                    [apex, 1.],
                    [1., 1.],
                    [(apex + 1.) * 0.5, 0.],
                ];
                &triangle
            },
            "rightBracket" => &[[-1., -1.], [-1., 1.], [1., 0.]],
            "line" => &[[-1., -1.], [1., 1.]],
            "custom" => {
                custom = custom::sites(&shape.self_contained_xml().ok()?, b)?;
                &custom
            },
            _ => return None,
        }
    } else {
        &RECT
    };
    let rotate = |p| transform.as_ref().map_or(p, |t| orient(p, t));
    let index = if let Some(i) = index {
        i
    } else {
        let mut selected = None;
        let mut distance = f64::INFINITY;
        for (i, &p) in sites.iter().enumerate() {
            // The right triangle's hypotenuse midpoint lies at its centre.
            let q = if right_triangle && i == 5 {
                [1., 0.]
            } else {
                p
            };
            let [x, y] = rotate(q);
            if x * direction[0] + y * direction[1] < 1e-9 {
                continue;
            }
            let d = (x - direction[0]).powi(2) + (y - direction[1]).powi(2);
            if d < distance {
                selected = Some(i as u32);
                distance = d;
            }
        }
        selected?
    };
    let [x, y] = *sites.get(index as usize)?;
    let [x, y] = rotate([x * b.width() as f64 * 0.5, y * b.height() as f64 * 0.5]);
    (x.is_finite() && y.is_finite()).then_some(([mid[0] + x, mid[1] + y], index))
}
