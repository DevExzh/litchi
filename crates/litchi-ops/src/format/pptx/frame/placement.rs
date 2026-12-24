//! Map between a connector's local frame and its two drawn ends (ECMA-376
//! Part 1 §20.1.7.6). Reflections act before the clockwise rotation.
use super::{DrawingFormat, Handle};
use litchi_drawingml::transform::Transform;
use litchi_pptx::shape::Bounds;

pub(super) type Point = [f64; 2];

pub(super) fn center(b: Bounds) -> Point {
    [
        b.x() as f64 + b.width() as f64 * 0.5,
        b.y() as f64 + b.height() as f64 * 0.5,
    ]
}

fn rotate([x, y]: Point, angle: i32, inverse: bool) -> Point {
    let (s, c) = match angle.rem_euclid(21_600_000) {
        0 => return [x, y],
        5_400_000 => (1., 0.),
        10_800_000 => return [-x, -y],
        16_200_000 => (-1., 0.),
        _ => (f64::from(angle) / 60_000.).to_radians().sin_cos(),
    };
    let s = if inverse { -s } else { s };
    [x * c - y * s, x * s + y * c]
}

fn reflect(p: Point, t: &Transform) -> Point {
    [
        if t.flip_horizontal() { -p[0] } else { p[0] },
        if t.flip_vertical() { -p[1] } else { p[1] },
    ]
}

pub(super) fn orient(p: Point, t: &Transform) -> Point {
    rotate(reflect(p, t), t.rotation().value(), false)
}

pub(super) fn ends(b: Bounds, t: &Transform) -> [Point; 2] {
    let [x, y] = center(b);
    let [u, v] = orient([b.width() as f64 * 0.5, b.height() as f64 * 0.5], t);
    [[x - u, y - v], [x + u, y + v]]
}

fn siblings(a: &Handle, b: &Handle) -> bool {
    a.parent().map(|g| g.position()) == b.parent().map(|g| g.position())
}

/// Map a point in the connector's coordinate system to the target's, the
/// inverse of [`local`].
pub(super) fn outward(connector: &Handle, target: &Handle, mut p: Point) -> Option<Point> {
    if siblings(connector, target) {
        return Some(p);
    }
    let mut parent = connector.parent();
    while let Some(g) = parent {
        let t = g.view().transform().ok()??;
        let b = g.view().bounds()?;
        let o = t.child_offset()?;
        let e = t.child_extent()?;
        let u = (p[0] - o.x().as_emu()? as f64) / e.width().as_emu() as f64 - 0.5;
        let v = (p[1] - o.y().as_emu()? as f64) / e.height().as_emu() as f64 - 0.5;
        let [dx, dy] = orient([u * b.width() as f64, v * b.height() as f64], &t);
        let [x, y] = center(b);
        p = [x + dx, y + dy];
        parent = g.parent();
    }
    p.iter().all(|v| v.is_finite()).then_some(p)
}

/// Walk the connector's parent chain into its child coordinate system.
/// Sites on siblings are already expressed in that system.
pub(super) fn local(connector: &Handle, target: &Handle, mut p: Point) -> Option<Point> {
    if siblings(connector, target) {
        return Some(p);
    }
    let mut groups = Vec::new();
    let mut parent = connector.parent();
    while let Some(g) = parent {
        parent = g.parent();
        groups.push(g);
    }
    for g in groups.iter().rev() {
        let t = g.view().transform().ok()??;
        let b = g.view().bounds()?;
        let [x, y] = center(b);
        let [dx, dy] = reflect(rotate([p[0] - x, p[1] - y], t.rotation().value(), true), &t);
        let o = t.child_offset()?;
        let e = t.child_extent()?;
        p = [
            o.x().as_emu()? as f64 + (0.5 + dx / b.width() as f64) * e.width().as_emu() as f64,
            o.y().as_emu()? as f64 + (0.5 + dy / b.height() as f64) * e.height().as_emu() as f64,
        ];
    }
    p.iter().all(|v| v.is_finite()).then_some(p)
}

/// Keep the midpoint fixed and undo the rotation on the end-to-end vector.
/// Round only when emitting the integer EMU transform.
pub(super) fn frame(
    [a, b]: [Point; 2],
    old: Option<&Transform>,
    fixed: Option<Point>,
    drawing: &mut DrawingFormat,
) -> (i64, i64, i64, i64) {
    let angle = drawing
        .rotation
        .unwrap_or_else(|| old.map_or(0, |t| t.rotation().value()));
    let [dx, dy] = rotate([b[0] - a[0], b[1] - a[1]], angle, true);
    let mut w = dx.abs().round();
    let mut h = dy.abs().round();
    // A quarter-turn puts both coordinates on half EMUs if the extents
    // have opposite parity. Choose the nearest representable extents that
    // keep the stationary end on its original grid.
    if let Some([x, _]) = fixed
        && angle.rem_euclid(10_800_000) == 5_400_000
        && (w + h + 2. * x).rem_euclid(2.) != 0.
    {
        let adjust = |extent: f64, desired: f64| {
            if desired < extent {
                extent - 1.
            } else {
                extent + 1.
            }
        };
        if (w - dx.abs()).abs() > (h - dy.abs()).abs() {
            w = adjust(w, dx.abs());
        } else {
            h = adjust(h, dy.abs());
        }
    }
    for (flip, delta, previous) in [
        (
            &mut drawing.flip_h,
            dx,
            old.is_some_and(Transform::flip_horizontal),
        ),
        (
            &mut drawing.flip_v,
            dy,
            old.is_some_and(Transform::flip_vertical),
        ),
    ] {
        if previous != (delta < 0.) && delta != 0. {
            flip.get_or_insert(delta < 0.);
        }
    }
    let [x, y] = if let Some(p) = fixed
        && angle % 5_400_000 == 0
    {
        let [u, v] = rotate([w.copysign(dx), h.copysign(dy)], angle, false);
        let sign = if p == a { 1. } else { -1. };
        [p[0] + sign * u * 0.5, p[1] + sign * v * 0.5]
    } else {
        [(a[0] + b[0]) * 0.5, (a[1] + b[1]) * 0.5]
    };
    (
        (x - w * 0.5).round() as i64,
        (y - h * 0.5).round() as i64,
        w as i64,
        h as i64,
    )
}
