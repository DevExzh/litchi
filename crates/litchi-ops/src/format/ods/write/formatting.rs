//! ODS cell formatting beyond the basic font, fill and wrap properties.
use litchi_ods::advanced::{CellAttribute as A, CellFormats, CellProperties, TextProperties};

use super::super::{
    feature_write, features,
    spec::{self, FormatKey, FormatKey::*},
};
use super::refusal;
use crate::{Code, Result, node::Value, value::Scalar};

static EDGES: [A; 6] = [
    A::Top,
    A::Bottom,
    A::Left,
    A::Right,
    A::DiagonalDown,
    A::DiagonalUp,
];
// In the border vocabulary's order, using the same widths as ODS conversion.
static LINES: &[&str] = &[
    "none",
    "0.75pt solid",
    "1.5pt solid",
    "2.25pt solid",
    "0.25pt solid",
    "0.75pt dashed",
    "1.5pt dashed",
    "0.75pt dotted",
    "2.25pt double",
    "0.75pt dash-dot",
    "1.5pt dash-dot",
    "0.75pt dash-dot-dot",
    "1.5pt dash-dot-dot",
];

#[derive(Clone, Debug, Default)]
pub(super) struct Format {
    pub extended: bool,
    pub cell: CellProperties,
    pub text: TextProperties,
    pub number: Option<String>,
    pub attrs: Vec<(A, String)>,
    lines: [Option<&'static str>; 6],
    colors: [Option<String>; 2],
    directions: [Option<bool>; 2],
    position: [Option<bool>; 2],
    locked: Option<bool>,
}

impl Format {
    pub(super) fn admit(
        &mut self,
        key: FormatKey,
        scalar: Option<Scalar<'_>>,
        name: &'static str,
    ) -> Result<()> {
        let Some(value) = scalar else {
            return Err(refusal(Code::InvalidValue, "missing ODS format value"));
        };
        self.extended = true;
        match (key, value) {
            (Border(i), Scalar::Token(s)) => self.lines[i] = Some(s),
            (Direction(i), Scalar::Bool(b)) => self.directions[i] = Some(b),
            (BorderColor | DiagonalColor, Scalar::Color(c)) => {
                if matches!(c.base(),crate::value::Base::Rgb(rgb) if !rgb.is_opaque()) {
                    return Err(refusal(
                        Code::InvalidValue,
                        "ODS border colors must be opaque",
                    ));
                }
                self.colors[usize::from(key == DiagonalColor)] = Some(feature_write::rgb(name, &c)?)
            },
            (Horizontal, Scalar::Token(s)) => {
                self.attrs.push((
                    A::AlignSource,
                    if s == "general" { "value-type" } else { "fix" }.into(),
                ));
                self.attrs.push((
                    A::Align,
                    match s {
                        "general" | "left" => "start",
                        "right" => "end",
                        s => s,
                    }
                    .into(),
                ));
            },
            (Vertical, Scalar::Token(s)) => {
                self.cell.vertical_align = Some(if s == "center" { "middle" } else { s }.into())
            },
            (ReadingOrder, Scalar::Token(s)) => self.attrs.push((
                A::WritingMode,
                match s {
                    "ltr" => "lr-tb",
                    "rtl" => "rl-tb",
                    _ => "page",
                }
                .into(),
            )),
            // ODF uses lengths and counterclockwise degrees. Follow the spreadsheet converter.
            (Indent, Scalar::Int(n)) => self.attrs.push((A::Margin, format!("{}pt", n * 10))),
            (Rotation, Scalar::Int(n)) => self
                .attrs
                .push((A::Rotation, if n > 90 { 450 - n } else { n }.to_string())),
            (Shrink, Scalar::Bool(b)) => self.attrs.push((A::Shrink, b.to_string())),
            (Underline, Scalar::Token(s)) => {
                self.text.underline = Some(s != "none");
                self.attrs.push((A::UnderlineType, s.into()));
            },
            (Strike, Scalar::Bool(b)) => self
                .attrs
                .push((A::Strike, if b { "solid" } else { "none" }.into())),
            (Sub | Super, Scalar::Bool(b)) => self.position[usize::from(key == Super)] = Some(b),
            (NumberFormat, Scalar::Text(s)) => self.number = Some(s.into()),
            (Locked, Scalar::Bool(b)) => self.locked = Some(b),
            _ => return Err(refusal(Code::InvalidValue, "invalid ODS cell formatting")),
        };
        Ok(())
    }

    pub(super) fn resolve(&mut self, base: Option<(&CellFormats, &str)>) -> Result<()> {
        let old = |key| base.and_then(|(styles, name)| styles.attribute(name, key));
        if let Some(locked) = self.locked {
            let protection = match (locked, old(A::Protection)) {
                (false, Some("hidden-and-protected")) => {
                    return Err(refusal(
                        Code::UnsupportedCapability,
                        "unlocking would reveal hidden cell content",
                    ));
                },
                (true, Some("hidden-and-protected")) => "hidden-and-protected",
                (b, Some(s)) if s.contains("formula-hidden") => {
                    if b {
                        "protected formula-hidden"
                    } else {
                        "formula-hidden"
                    }
                },
                (true, _) => "protected",
                _ => "none",
            };
            self.attrs.push((A::Protection, protection.into()));
        }
        let position = match self.position {
            [Some(true), Some(true)] => {
                return Err(refusal(
                    Code::InvalidArgument,
                    "a cell cannot be both subscript and superscript",
                ));
            },
            [Some(true), _] => Some("sub 58%"),
            [_, Some(true)] => Some("super 58%"),
            [None, None] => None,
            [None, _] if old(A::Position).is_some_and(|s| s.starts_with("sub")) => None,
            [_, None] if old(A::Position).is_some_and(|s| s.starts_with("super")) => None,
            _ => Some("0% 100%"),
        };
        if let Some(value) = position {
            self.attrs.push((A::Position, value.into()));
        }
        // A direction enables a line. A diagonal style alone defaults to top left
        // to bottom right only when neither diagonal was previously present.
        let visible = |edge| old(edge).filter(|s| *s != "none");
        let mut directions = self.directions;
        if self.lines[4].is_some()
            && directions == [None, None]
            && !EDGES[4..].iter().any(|&k| visible(k).is_some())
        {
            directions[0] = Some(true);
        }
        let mut painted = [false; 2];
        for (i, &edge) in EDGES.iter().enumerate() {
            let diagonal = usize::from(i >= 4);
            let previous = visible(edge);
            let color = self.colors[diagonal].as_deref();
            let (line, direction) = if i < 4 {
                (self.lines[i].or(self.lines[5]), None)
            } else {
                let enabled = directions[i - 4];
                if enabled.is_none() && previous.is_none() {
                    continue;
                }
                (self.lines[4], enabled)
            };
            if direction.is_none() && line.is_none() && (color.is_none() || previous.is_none()) {
                continue;
            }
            let value = if direction == Some(false) || line == Some("none") {
                "none".into()
            } else {
                painted[diagonal] = true;
                let (prior, ink) = previous
                    .and_then(|s| s.rsplit_once(' '))
                    .unwrap_or(("0.75pt solid", "#000000"));
                let style = line
                    .and_then(|s| spec::LINE.index(s))
                    .map_or(prior, |index| LINES[index]);
                format!("{style} {}", color.unwrap_or(ink))
            };
            self.attrs.push((edge, value));
        }
        if self
            .colors
            .iter()
            .zip(painted)
            .any(|(color, painted)| color.is_some() && !painted)
        {
            return Err(refusal(
                Code::InvalidValue,
                "a border color needs a visible border",
            ));
        }
        Ok(())
    }
}

pub(in crate::format::ods) fn value(
    formats: &CellFormats,
    name: &str,
    i: usize,
) -> Option<Value<'static>> {
    let key = *spec::EXTRA_KEYS.get(i)?;
    let get = |key| formats.attribute(name, key);
    let diagonal = || {
        EDGES[4..]
            .iter()
            .find_map(|&k| get(k).filter(|s| *s != "none"))
    };
    Some(match key {
        Border(edge) => {
            let v = if edge == 4 {
                diagonal()
                    .or_else(|| get(A::DiagonalDown))
                    .or_else(|| get(A::DiagonalUp))?
            } else {
                get(EDGES[edge])?
            };
            let line = v.rsplit_once(' ').map_or(v, |(line, _)| line);
            Value::Token(spec::LINE.values()[LINES.iter().position(|&s| s == line)?])
        },
        Direction(i) => Value::Bool(get(EDGES[4 + i])? != "none"),
        DiagonalColor => features::color(diagonal()?.rsplit_once(' ')?.1)?,
        Horizontal => Value::Token(if get(A::AlignSource) == Some("value-type") {
            "general"
        } else {
            match get(A::Align)? {
                "start" | "left" => "left",
                "end" | "right" => "right",
                "center" => "center",
                "justify" => "justify",
                _ => return None,
            }
        }),
        Vertical => Value::Token(
            match formats
                .lineage(name)
                .find_map(|s| s.cell.vertical_align.as_deref())?
            {
                "middle" => "center",
                "top" => "top",
                "bottom" => "bottom",
                _ => return None,
            },
        ),
        ReadingOrder => Value::Token(match get(A::WritingMode)? {
            "lr" | "lr-tb" => "ltr",
            "rl" | "rl-tb" => "rtl",
            "page" => "context",
            _ => return None,
        }),
        Indent => Value::Int(get(A::Margin)?.strip_suffix("pt")?.parse::<i64>().ok()? / 10),
        Rotation => {
            let degrees = get(A::Rotation)?.parse::<i64>().ok()?;
            Value::Int(match degrees {
                0..=90 => degrees,
                270..=359 => 450 - degrees,
                _ => return None,
            })
        },
        Shrink => Value::Bool(get(A::Shrink)?.parse().ok()?),
        Underline => Value::Token(if !formats.lineage(name).find_map(|s| s.text.underline)? {
            "none"
        } else if get(A::UnderlineType) == Some("double") {
            "double"
        } else {
            "single"
        }),
        Strike => Value::Bool(get(A::Strike)? != "none"),
        Sub | Super => Value::Bool(
            get(A::Position)?.split_whitespace().next()?
                == if key == Sub { "sub" } else { "super" },
        ),
        NumberFormat => Value::Text(formats.number_format(name)?.into()),
        Locked => Value::Bool(get(A::Protection)?.contains("protected")),
        _ => return None,
    })
}
