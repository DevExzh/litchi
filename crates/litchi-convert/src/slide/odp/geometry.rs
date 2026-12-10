//! Enhanced geometry with explicit move, line, cubic, close and subpath commands.

use super::*;
use crate::shared::odf::xml::escaped;
use litchi_odf_common::namespace::DRAWNS;
use std::fmt::Write as _;

/// DrawingML presets and the predefined `OpenDocument` shapes that draw them
/// with the same default geometry and orientation.
const TYPES: &[(&str, &str)] = &[
    ("rect", "rectangle"),
    ("roundRect", "round-rectangle"),
    ("ellipse", "ellipse"),
    ("triangle", "isosceles-triangle"),
    ("rtTriangle", "right-triangle"),
    ("diamond", "diamond"),
    ("parallelogram", "parallelogram"),
    ("hexagon", "hexagon"),
    ("octagon", "octagon"),
    ("pentagon", "pentagon"),
    ("homePlate", "pentagon-right"),
    ("chevron", "chevron"),
    ("plus", "cross"),
    ("star4", "star4"),
    ("star5", "star5"),
    ("star8", "star8"),
    ("star24", "star24"),
    ("rightArrow", "right-arrow"),
    ("leftArrow", "left-arrow"),
    ("upArrow", "up-arrow"),
    ("downArrow", "down-arrow"),
    ("leftRightArrow", "left-right-arrow"),
    ("upDownArrow", "up-down-arrow"),
    ("quadArrow", "quad-arrow"),
    ("notchedRightArrow", "notched-right-arrow"),
    ("stripedRightArrow", "striped-right-arrow"),
    ("heart", "heart"),
    ("lightningBolt", "lightning"),
    ("sun", "sun"),
    ("moon", "moon"),
    ("smileyFace", "smiley"),
    ("can", "can"),
    ("cube", "cube"),
    ("donut", "ring"),
    ("blockArc", "block-arc"),
    ("flowChartProcess", "flowchart-process"),
    ("flowChartAlternateProcess", "flowchart-alternate-process"),
    ("flowChartDecision", "flowchart-decision"),
    ("flowChartTerminator", "flowchart-terminator"),
    ("flowChartDocument", "flowchart-document"),
    ("flowChartConnector", "flowchart-connector"),
    ("wedgeRectCallout", "rectangular-callout"),
    ("wedgeRoundRectCallout", "round-rectangular-callout"),
    ("wedgeEllipseCallout", "round-callout"),
    ("cloudCallout", "cloud-callout"),
];

/// The coordinate space of a predefined shape's modifiers.
const SPACE: i64 = 21_600;

/// Writes the geometry of a custom shape. Returns whether the geometry is
/// approximated.
pub(super) fn write(g: &Geometry, flip_h: bool, flip_v: bool) -> (String, bool) {
    let mut mirror = String::new();
    if flip_h {
        mirror.push_str(r#" draw:mirror-horizontal="true""#);
    }
    if flip_v {
        mirror.push_str(r#" draw:mirror-vertical="true""#);
    }
    match g {
        Geometry::Preset { preset, adjust } => {
            let token = preset.token();
            if token == "line" {
                return (
                    format!(
                        r#"<draw:enhanced-geometry svg:viewBox="0 0 {SPACE} {SPACE}" draw:type="non-primitive" draw:enhanced-path="M 0 0 L {SPACE} {SPACE} F N"{mirror}/>"#
                    ),
                    false,
                );
            }
            let Some(&(_, ty)) = TYPES.iter().find(|(t, _)| *t == token) else {
                // The rectangle stands in for the preset; the type name lets a
                // reader restore it.
                return (
                    format!(
                        r#"<draw:enhanced-geometry svg:viewBox="0 0 {SPACE} {SPACE}" draw:type="ooxml-{}" draw:enhanced-path="M 0 0 L {SPACE} 0 {SPACE} {SPACE} 0 {SPACE} Z N"{mirror}/>"#,
                        escaped(token)
                    ),
                    true,
                );
            };
            let mut modifiers = String::new();
            let mut loss = false;
            match (token, adjust.as_slice()) {
                (_, []) => {},
                // The corner radius as a share of the shorter side.
                ("roundRect", [(name, value)]) if name == "adj" => {
                    let _ = write!(
                        modifiers,
                        r#" draw:modifiers="{}""#,
                        value.clamp(&0, &50_000) * SPACE / 100_000
                    );
                },
                _ => loss = true,
            }
            (
                format!(r#"<draw:enhanced-geometry draw:type="{ty}"{modifiers}{mirror}/>"#),
                loss,
            )
        },
        Geometry::Custom(paths) => {
            let Some(first) = paths.first() else {
                return (String::new(), true);
            };
            let mut path = String::new();
            let mut loss = false;
            for p in paths {
                loss |= (p.width, p.height) != (first.width, first.height);
                for c in &p.commands {
                    match c {
                        PathCommand::MoveTo(x, y) => {
                            let _ = write!(path, "M {x} {y} ");
                        },
                        PathCommand::LineTo(x, y) => {
                            let _ = write!(path, "L {x} {y} ");
                        },
                        PathCommand::CubicTo([(a, b), (c, d), (x, y)]) => {
                            let _ = write!(path, "C {a} {b} {c} {d} {x} {y} ");
                        },
                        PathCommand::Close => path.push_str("Z "),
                    }
                }
                if !p.filled {
                    path.push_str("F ");
                }
                if !p.stroked {
                    path.push_str("S ");
                }
                path.push_str("N ");
            }
            (
                format!(
                    r#"<draw:enhanced-geometry svg:viewBox="0 0 {} {}" draw:type="non-primitive" draw:enhanced-path="{}"{mirror}/>"#,
                    first.width,
                    first.height,
                    path.trim_end()
                ),
                loss,
            )
        },
    }
}

/// Reads the geometry of a custom shape, and whether its modifiers were left out.
pub(super) fn read(n: Node<'_, '_>) -> Option<(Geometry, bool)> {
    let ty = n.attribute((DRAWNS, "type")).unwrap_or("");
    let preset = TYPES
        .iter()
        .find(|(_, t)| *t == ty)
        .map_or_else(|| ty.strip_prefix("ooxml-").unwrap_or(ty), |(p, _)| *p);
    if let Ok(preset) = preset.parse::<Preset>() {
        let modifiers = n
            .attribute((DRAWNS, "modifiers"))
            .map(|m| m.split_whitespace().collect::<Vec<_>>())
            .unwrap_or_default();
        let mut adjust = vec![];
        let mut loss = false;
        match (preset.token(), modifiers.as_slice()) {
            (_, []) => {},
            ("roundRect", [value]) if !ty.starts_with("ooxml-") => {
                match value.parse::<f64>().ok().filter(|v| v.is_finite()) {
                    Some(v) => adjust.push((
                        "adj".to_owned(),
                        ((v * 100_000. / SPACE as f64).round() as i64).clamp(0, 50_000),
                    )),
                    None => loss = true,
                }
            },
            _ => loss = true,
        }
        return Some((Geometry::Preset { preset, adjust }, loss));
    }
    let data = n.attribute((DRAWNS, "enhanced-path"))?;
    let view = n
        .attribute((SVGNS, "viewBox"))
        .unwrap_or("0 0 21600 21600")
        .split_whitespace()
        .map(str::parse::<i64>)
        .collect::<Result<Vec<_>, _>>()
        .ok()?;
    let [ox, oy, width, height] = view.as_slice() else {
        return None;
    };
    if *width <= 0 || *height <= 0 {
        return None;
    }
    let template = Path {
        width: *width,
        height: *height,
        commands: Vec::new(),
        filled: true,
        stroked: true,
    };
    let mut current = template.clone();
    let mut paths = Vec::new();
    let mut op = "";
    let mut tokens = data
        .split(|c: char| c.is_ascii_whitespace() || c == ',')
        .filter(|s| !s.is_empty())
        .peekable();
    while let Some(&v) = tokens.peek() {
        if v.as_bytes().first().is_some_and(u8::is_ascii_alphabetic) {
            op = tokens.next()?;
        }
        let mut coord = |base: i64| tokens.next()?.parse::<i64>().ok()?.checked_sub(base);
        match op {
            "M" => {
                current
                    .commands
                    .push(PathCommand::MoveTo(coord(*ox)?, coord(*oy)?));
                op = "L";
            },
            "L" => current
                .commands
                .push(PathCommand::LineTo(coord(*ox)?, coord(*oy)?)),
            "C" => current.commands.push(PathCommand::CubicTo([
                (coord(*ox)?, coord(*oy)?),
                (coord(*ox)?, coord(*oy)?),
                (coord(*ox)?, coord(*oy)?),
            ])),
            "Z" => {
                current.commands.push(PathCommand::Close);
                op = "";
            },
            "F" => {
                current.filled = false;
                op = "";
            },
            "S" => {
                current.stroked = false;
                op = "";
            },
            "N" => {
                if !current.commands.is_empty() {
                    paths.push(std::mem::replace(&mut current, template.clone()));
                }
                op = "";
            },
            _ => return None,
        }
    }
    if !current.commands.is_empty() {
        paths.push(current)
    }
    (!paths.is_empty()).then_some((Geometry::Custom(paths), false))
}
