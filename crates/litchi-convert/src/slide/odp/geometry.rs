//! Enhanced geometry with explicit move, line, cubic, close and subpath commands.

use super::*;
use crate::shared::odf::xml::escaped;
use litchi_odf_common::namespace::DRAWNS;
use std::fmt::Write as _;

pub(super) fn write(g: &Geometry) -> (String, bool) {
    match g {
        Geometry::Preset { preset, adjust } => {
            let ty = match preset.token() {
                "rect" => "rectangle",
                "roundRect" => "round-rectangle",
                "ellipse" => "ellipse",
                "triangle" => "isosceles-triangle",
                "rtTriangle" => "right-triangle",
                "diamond" => "diamond",
                s => {
                    return (
                        format!(
                            r#"<draw:enhanced-geometry draw:type="ooxml-{}"/>"#,
                            escaped(s)
                        ),
                        true,
                    );
                },
            };
            (
                format!(r#"<draw:enhanced-geometry draw:type="{ty}"/>"#),
                !adjust.is_empty(),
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
                    r#"<draw:enhanced-geometry svg:viewBox="0 0 {} {}" draw:type="non-primitive" draw:enhanced-path="{}"/>"#,
                    first.width,
                    first.height,
                    path.trim_end()
                ),
                loss,
            )
        },
    }
}

pub(super) fn read(n: Node<'_, '_>) -> Option<Geometry> {
    let ty = n.attribute((DRAWNS, "type")).unwrap_or("");
    let preset = match ty {
        "rectangle" => "rect",
        "round-rectangle" => "roundRect",
        "isosceles-triangle" => "triangle",
        "right-triangle" => "rtTriangle",
        s => s.strip_prefix("ooxml-").unwrap_or(s),
    };
    if let Ok(preset) = preset.parse() {
        return Some(Geometry::Preset {
            preset,
            adjust: vec![],
        });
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
    (!paths.is_empty()).then_some(Geometry::Custom(paths))
}
