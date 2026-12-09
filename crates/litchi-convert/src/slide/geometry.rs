//! OfficeArt path coordinates and preset handles in DrawingML units.

use litchi_ppt::odraw::prop::{Id, Props};
use litchi_ppt::shapes::geometry::{extract_segment_info, extract_vertices};

use super::model::{Geometry, Path, PathCommand, Xfrm};

/// Decode the actual vertex width and the MSOPATHINFO words in pSegmentInfo
/// ([MS-ODRAW] 2.2.53–54). A failed or unresolved path is reported by the caller.
pub(super) fn freeform(props: &Props<'_>, compact: bool) -> Option<(Geometry, bool)> {
    let left = i64::from(props.get_int(Id::GeomLeft).unwrap_or(0));
    let top = i64::from(props.get_int(Id::GeomTop).unwrap_or(0));
    let width = i64::from(props.get_int(Id::GeomRight).unwrap_or(21_600)) - left;
    let height = i64::from(props.get_int(Id::GeomBottom).unwrap_or(21_600)) - top;
    if width < 0 || height < 0 {
        return None;
    }
    let vertices = extract_vertices(props)?;
    let mut points = vertices.iter().map(|(x, y)| {
        // Guide references require evaluation in the shape coordinate space.
        let guide = |v: i32| (0x8000_0000..=0x8000_007f).contains(&v.cast_unsigned());
        (!guide(x) && !guide(y)).then_some((i64::from(x) - left, i64::from(y) - top))
    });
    let new_path = || Path {
        width: width.max(1),
        height: height.max(1),
        filled: true,
        stroked: true,
        commands: Vec::new(),
    };
    let mut path = new_path();
    let mut paths = Vec::new();
    if let Some(segments) = extract_segment_info(props).filter(|s| !s.is_empty()) {
        let words = segments.chunks_exact(2);
        if !words.remainder().is_empty() {
            return None;
        }
        for word in words {
            let raw = u16::from_le_bytes([word[0], word[1]]);
            let count = raw & 0x1fff;
            match raw >> 13 {
                0 => {
                    for _ in 0..count {
                        let (x, y) = points.next()??;
                        line_to(&mut path.commands, x, y, compact);
                    }
                },
                1 => {
                    for _ in 0..count {
                        path.commands.push(PathCommand::CubicTo([
                            points.next()??,
                            points.next()??,
                            points.next()??,
                        ]));
                    }
                },
                2 => {
                    let (x, y) = points.next()??;
                    path.commands.push(PathCommand::MoveTo(x, y));
                },
                3 => path.commands.push(PathCommand::Close),
                4 => {
                    if !path.commands.is_empty() {
                        paths.push(std::mem::replace(&mut path, new_path()));
                    }
                },
                5 => match (raw >> 8) & 31 {
                    10 => path.filled = false,
                    11 => path.stroked = false,
                    // Vertex editing hints precede the line or cubic commands that draw them.
                    12..=20 => {},
                    _ => return None,
                },
                _ => return None,
            }
        }
        if points.next().is_some() {
            return None;
        }
    } else {
        let kind = props.get_int(Id::ShapePath).unwrap_or(1);
        let (x, y) = points.next()??;
        path.commands.push(PathCommand::MoveTo(x, y));
        match kind {
            0 | 1 => {
                for point in points {
                    let (x, y) = point?;
                    line_to(&mut path.commands, x, y, compact);
                }
            },
            2 | 3 => {
                while let Some(control) = points.next() {
                    path.commands.push(PathCommand::CubicTo([
                        control?,
                        points.next()??,
                        points.next()??,
                    ]));
                }
            },
            _ => return None,
        }
        if matches!(kind, 1 | 3) {
            path.commands.push(PathCommand::Close);
        }
    }
    if !path.commands.is_empty() {
        paths.push(path);
    }
    if paths.is_empty()
        || paths
            .iter()
            .any(|p| !matches!(p.commands.first(), Some(PathCommand::MoveTo(..))))
    {
        return None;
    }
    let mut approximated = false;
    if compact {
        for path in &mut paths {
            approximated |= simplify_line_segments(path);
        }
    }
    Some((Geometry::Custom(paths), approximated))
}

/// Three events per line vertex, plus the shape and path wrappers. Dense
/// drawings can exceed the OPC XML event ceiling even with quite short paths.
pub(super) fn dense(shapes: &[litchi_ppt::odraw::Shape<'_>]) -> bool {
    fn cost(shapes: &[litchi_ppt::odraw::Shape<'_>]) -> usize {
        shapes
            .iter()
            .map(|s| {
                let points = s
                    .props()
                    .get_array(Id::Vertices)
                    .map_or(0, |a| usize::from(a.element_count()));
                32 + points * 3 + cost(s.children())
            })
            .sum()
    }
    cost(shapes) >= xml_minifier::audit::Limits::default().max_events()
}

fn line_to(commands: &mut Vec<PathCommand>, x: i64, y: i64, compact: bool) {
    if compact {
        // Remove only intermediate points on the same directed straight
        // line, retaining reversals, corners, moves and curve controls.
        while let [
            ..,
            PathCommand::MoveTo(ax, ay) | PathCommand::LineTo(ax, ay),
            PathCommand::LineTo(bx, by),
        ] = commands.as_slice()
        {
            let (dx, dy) = (i128::from(bx - ax), i128::from(by - ay));
            let (ex, ey) = (i128::from(x - bx), i128::from(y - by));
            if dx * ey != dy * ex || dx * ex + dy * ey < 0 {
                break;
            }
            commands.pop();
        }
    }
    commands.push(PathCommand::LineTo(x, y));
}

/// Omit an intermediate line vertex only when its displacement is less
/// than half a coordinate unit (or one thousandth of the shorter side).
/// Retaining both neighbours prevents the error accumulating along the path.
fn simplify_line_segments(path: &mut Path) -> bool {
    let tolerance = (path.width.min(path.height) as f64 / 1000.0).max(0.5);
    let commands = &mut path.commands;
    let mut write = 0;
    let mut previous_kept = true;
    for index in 0..commands.len() {
        let remove = previous_kept
            && index > 0
            && index + 1 < commands.len()
            && match commands[index - 1..=index + 1] {
                [
                    PathCommand::MoveTo(ax, ay) | PathCommand::LineTo(ax, ay),
                    PathCommand::LineTo(bx, by),
                    PathCommand::LineTo(cx, cy),
                ] => {
                    let (dx, dy) = ((cx - ax) as f64, (cy - ay) as f64);
                    let (ex, ey) = ((bx - ax) as f64, (by - ay) as f64);
                    let length = dx * dx + dy * dy;
                    let projection = ex * dx + ey * dy;
                    let det = dx * ey - dy * ex;
                    length > 0.0
                        && (0.0..=length).contains(&projection)
                        && det * det <= tolerance * tolerance * length
                },
                _ => false,
            };
        if !remove {
            commands[write] = commands[index];
            write += 1;
        }
        previous_kept = !remove;
    }
    let changed = commands.len() != write;
    commands.truncate(write);
    commands.shrink_to_fit();
    changed
}

pub(super) fn adjustments(
    spt: u16,
    props: &Props<'_>,
    xfrm: Option<Xfrm>,
) -> Option<Vec<(String, i64)>> {
    let value = |n: u16| props.get_int(Id::from(327 + n)).map(i64::from);
    let mut adjust = Vec::new();
    if (0..10).all(|n| value(n).is_none()) {
        return Some(adjust);
    }
    let percent = |v: i64| v * 100_000 / 21_600;
    let (w, h) = xfrm.map_or((1, 1), |f| (f.cx.max(1), f.cy.max(1)));
    let shortest = w.min(h);
    let relative = |n: i64, side: i64| {
        i64::try_from(i128::from(n) * 100_000 * i128::from(side) / (21_600 * i128::from(shortest)))
            .unwrap_or(i64::MAX)
            .clamp(i64::from(i32::MIN), i64::from(i32::MAX))
    };
    let mut add = |name: &str, v: i64| adjust.push((name.to_owned(), v));
    let first = value(0);
    match spt {
        2 | 5 | 10 | 11 | 16 => {
            if let Some(v) = first {
                add("adj", percent(v));
            }
        },
        7..=9 => {
            if let Some(v) = first {
                add("adj", relative(v, w));
            }
        },
        15 | 55 => {
            if let Some(v) = first {
                add("adj", relative(21_600 - v, w));
            }
        },
        22 => {
            if let Some(v) = first {
                add("adj", relative(v, h));
            }
        },
        19 => {
            for (n, name) in [(0, "adj1"), (1, "adj2")] {
                if let Some(v) = value(n) {
                    add(name, (v * 60_000 / 65536).rem_euclid(21_600_000));
                }
            }
        },
        13 | 66..=70 | 93 | 94 => {
            let vertical = matches!(spt, 67 | 68 | 70);
            if let Some(inset) = value(1) {
                add("adj1", 100_000 - percent(2 * inset));
            }
            if let Some(v) = first {
                let head = if matches!(spt, 13 | 67 | 93 | 94) {
                    21_600 - v
                } else {
                    v
                };
                add("adj2", relative(head, if vertical { h } else { w }));
            }
        },
        32..=40 => {
            // Connector2 has a fixed elbow. Subsequent presets expose one
            // additional normalized bend coordinate apiece.
            let count = match spt {
                34 | 38 => 1,
                35 | 39 => 2,
                36 | 40 => 3,
                _ => 0,
            };
            for n in 0..count {
                if let Some(v) = value(n) {
                    add(&format!("adj{}", n + 1), percent(v));
                }
            }
        },
        61..=63 | 106 => {
            for (n, name) in [(0, "adj1"), (1, "adj2")] {
                if let Some(v) = value(n) {
                    add(name, percent(v - 10_800));
                }
            }
        },
        _ => return None,
    }
    Some(adjust)
}

/// The OfficeArt geometric-text presets in MSOSPT order.
pub(super) fn text_warp(spt: u16) -> Option<super::model::TextPreset> {
    use super::model::TextPreset::*;
    const WARPS: &[super::model::TextPreset] = &[
        Plain,
        Stop,
        Triangle,
        TriangleInverted,
        Chevron,
        ChevronInverted,
        RingInside,
        RingOutside,
        ArchUp,
        ArchDown,
        Circle,
        Button,
        ArchUpPour,
        ArchDownPour,
        CirclePour,
        ButtonPour,
        CurveUp,
        CurveDown,
        CascadeUp,
        CascadeDown,
        Wave1,
        Wave2,
        DoubleWave1,
        Wave4,
        Inflate,
        Deflate,
        InflateBottom,
        DeflateBottom,
        InflateTop,
        DeflateTop,
        DeflateInflate,
        DeflateInflateDeflate,
        FadeRight,
        FadeLeft,
        FadeUp,
        FadeDown,
        SlantUp,
        SlantDown,
        CanUp,
        CanDown,
    ];
    WARPS.get(usize::from(spt.checked_sub(136)?)).copied()
}

pub(super) fn warp_adjustments(spt: u16, props: &Props<'_>) -> [Option<i64>; 2] {
    let mut result = [None; 2];
    let two = matches!(spt, 148..=151 | 156..=159);
    if let Some(v) = props.get_int(Id::AdjustValue).map(i64::from) {
        let value = match spt {
            144..=151 => (v * 60_000 / 65_536).rem_euclid(21_600_000),
            _ => v * 100_000 / 21_600,
        };
        result[0] = Some(value);
    }
    if two && let Some(v) = props.get_int(Id::from(328u16)).map(i64::from) {
        let value = if (156..=159).contains(&spt) {
            v - 10_800
        } else {
            v
        };
        result[1] = Some(value * 100_000 / 21_600);
    }
    result
}
