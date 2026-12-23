//! ODS cell formatting beyond the basic font, fill and wrap properties.
use litchi_ods::advanced::{
    CellAttribute as A, CellFormatRef, CellProperties, TextProperties, sheet_features::length_cm,
};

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

// ODF uses the XSL-FO border shorthand. Width, line and colour may
// occur in any order, and a missing colour follows the text colour.
#[derive(Clone, Copy, Default)]
struct Line<'a> {
    width: Option<&'a str>,
    pattern: Option<&'a str>,
    ink: Option<&'a str>,
}

pub(in crate::format::ods) fn points(length: &str) -> Option<f64> {
    let n = length_cm(length)? * 72.0 / 2.54;
    n.is_finite().then_some(n)
}

impl<'a> Line<'a> {
    fn parse(raw: &'a str) -> Option<Self> {
        let mut line = Self::default();
        for part in raw.split_ascii_whitespace() {
            let slot = if part.starts_with('#') {
                &mut line.ink
            } else if matches!(part, "thin" | "medium" | "thick") || points(part).is_some() {
                &mut line.width
            } else {
                &mut line.pattern
            };
            if slot.replace(part).is_some() {
                return None;
            }
        }
        Some(line)
    }

    fn visible(self) -> bool {
        !matches!(self.pattern, None | Some("none" | "hidden"))
    }

    // Calc rounds lengths when converting from its internal units.
    fn token(self) -> Option<&'static str> {
        let width = match self.width {
            Some("thin") => 0.75,
            Some("thick") => 2.25,
            None | Some("medium") => 1.5,
            Some(length) => points(length)?,
        };
        let medium = usize::from(width >= 1.125);
        let index = match self.pattern? {
            "none" | "hidden" => 0,
            "solid" if width < 0.5 => 4,
            "solid" if width >= 1.875 => 3,
            "solid" => 1 + medium,
            "dashed" => 5 + medium,
            "dotted" => 7,
            "double" => 8,
            "dash-dot" => 9 + medium,
            "dash-dot-dot" => 11 + medium,
            _ => return None,
        };
        Some(spec::LINE.values()[index])
    }
}

pub(in crate::format::ods) fn position(value: &str) -> Option<i8> {
    match value.split_whitespace().next()? {
        "super" => Some(1),
        "sub" => Some(-1),
        n => {
            let n = n.strip_suffix('%')?.parse::<f64>().ok()?;
            n.is_finite().then_some(i8::from(n > 0.) - i8::from(n < 0.))
        },
    }
}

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
    pub(super) fn prepare(
        entries: &[(FormatKey, &'static str, Value<'_>)],
        base: Option<CellFormatRef<'_>>,
    ) -> Result<Option<Self>> {
        let mut all_edges = false;
        let mut explicit_direction = false;
        let mut enabling_diagonal = false;
        for &(key, _, ref assignment) in entries {
            match key {
                Border(5) => all_edges = true,
                Direction(_) => {
                    explicit_direction = true;
                    enabling_diagonal |= matches!(assignment, Value::Bool(true))
                        && value(base, key).as_ref() != Some(assignment);
                },
                _ => {},
            }
        }
        if [Sub, Super].iter().all(|key| {
            entries
                .iter()
                .any(|(k, _, v)| k == key && *v == Value::Bool(true))
        }) {
            return Err(refusal(
                Code::InvalidArgument,
                "a cell cannot be both subscript and superscript",
            ));
        }
        let mut format = None;
        for &(key, name, ref assignment) in entries {
            // A side overrides border.all. The current diagonal values describe
            // only visible lines, so a newly enabled line still needs them.
            let required = match key {
                Border(0..=3) => all_edges,
                Border(4) | DiagonalColor => enabling_diagonal,
                _ => false,
            };
            if !required && value(base, key).as_ref() == Some(assignment) {
                continue;
            }
            let changes = format.get_or_insert_with(Self::default);
            changes
                .admit(key, assignment.as_scalar(), name)
                .map_err(|e| e.with_property_wire(name))?;
        }
        if let Some(changes) = format.as_mut()
            && changes.extended
        {
            changes.resolve(base, explicit_direction)?;
        }
        Ok(format)
    }

    fn admit(&mut self, key: FormatKey, value: Scalar<'_>, name: &'static str) -> Result<()> {
        match (key, value) {
            (Bold, Scalar::Bool(b)) => self.text.bold = Some(b),
            (Italic, Scalar::Bool(b)) => self.text.italic = Some(b),
            (Wrap, Scalar::Bool(b)) => self.cell.wrap = Some(b),
            (Name, Scalar::Text(s)) => self.text.font_family = Some(s.to_owned()),
            (Size, Scalar::Length(l)) => self.text.font_size_pt = Some(l.points()),
            (Color | Fill, Scalar::Color(c)) => {
                let color = match c.base() {
                    crate::value::Base::Rgb(rgb) if !rgb.is_opaque() => {
                        if key != Fill || rgb.alpha() != 0 || !c.transforms().is_empty() {
                            return Err(refusal(
                                Code::InvalidValue,
                                "ODS cell colors must be opaque except for transparent fills",
                            ));
                        }
                        "transparent".to_owned()
                    },
                    _ => feature_write::rgb(name, &c)?,
                };
                if key == Fill {
                    self.cell.background = Some(color);
                } else {
                    self.text.color = Some(color);
                }
            },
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
        self.extended |= !matches!(key, Bold | Italic | Name | Size | Color | Fill | Wrap);
        Ok(())
    }

    fn resolve(&mut self, base: Option<CellFormatRef<'_>>, explicit_direction: bool) -> Result<()> {
        let old = |key| base.and_then(|style| style.attribute(key));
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
            [Some(true), _] => Some("sub 58%"),
            [_, Some(true)] => Some("super 58%"),
            [None, None] => None,
            _ => Some("0% 100%"),
        };
        if let Some(value) = position {
            self.attrs.push((A::Position, value.into()));
        }
        // Even an unchanged explicit false suppresses the default direction.
        let visible = |edge| {
            old(edge)
                .and_then(Line::parse)
                .filter(|line| line.visible())
        };
        let mut directions = self.directions;
        if self.lines[4].is_some()
            && !explicit_direction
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
                let prior = previous.unwrap_or_default();
                let mut border = if let Some(index) = line.and_then(|s| spec::LINE.index(s)) {
                    LINES[index].to_owned()
                } else if let Some(pattern) = prior.pattern {
                    match prior.width {
                        Some(width) => format!("{width} {pattern}"),
                        None => pattern.to_owned(),
                    }
                } else {
                    LINES[1].to_owned()
                };
                if let Some(ink) = color
                    .or(prior.ink)
                    .or_else(|| previous.is_none().then_some("#000000"))
                {
                    border.push(' ');
                    border.push_str(ink);
                }
                border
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
    style: Option<CellFormatRef<'_>>,
    key: FormatKey,
) -> Option<Value<'_>> {
    // ODF's initial style:cell-protect value is protected.
    if key == Locked {
        let protection = style.and_then(|s| s.attribute(A::Protection));
        return Some(Value::Bool(
            protection.is_none_or(|v| v.contains("protected")),
        ));
    }
    let style = style?;
    let get = |key| style.attribute(key);
    let line = |i: usize| Line::parse(get(EDGES[i])?);
    Some(match key {
        Bold | Italic | Name | Size | Color | Fill | Wrap => {
            return style.lineage().find_map(|style| {
                let text = &style.text;
                Some(match key {
                    Bold => Value::Bool(text.bold?),
                    Italic => Value::Bool(text.italic?),
                    Name => Value::Text(text.font_family.as_deref()?.into()),
                    Size => Value::Length(crate::value::Length::from_emu(
                        (text.font_size_pt? * 12700.0).round() as i64,
                    )),
                    Color => features::color(text.color.as_deref()?)?,
                    Fill => features::color(style.cell.background.as_deref()?)?,
                    Wrap => Value::Bool(style.cell.wrap?),
                    _ => return None,
                })
            });
        },
        Border(4) | DiagonalColor => {
            let down = line(4);
            let up = line(5);
            let mut visible = [down, up].into_iter().flatten().filter(|s| s.visible());
            let Some(first) = visible.next() else {
                return (key == Border(4) && (down.is_some() || up.is_some()))
                    .then_some(Value::Token("none"));
            };
            let other = visible.next();
            if key == DiagonalColor {
                let color = first.ink?;
                if let Some(other) = other
                    && !color.eq_ignore_ascii_case(other.ink?)
                {
                    return None;
                }
                if color.len() != 7 {
                    return None;
                }
                features::color(color)?
            } else {
                let token = first.token()?;
                if let Some(other) = other
                    && other.token()? != token
                {
                    return None;
                }
                Value::Token(token)
            }
        },
        Border(i) if i < 4 => Value::Token(line(i)?.token()?),
        Direction(i) => Value::Bool(line(i + 4)?.visible()),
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
            match style
                .lineage()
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
        Indent => {
            let pt = points(get(A::Margin)?)?;
            if !(0.0..=2550.05).contains(&pt) {
                return None;
            }
            // Recover a ten-point step despite Calc's rounded unit conversion.
            Value::Int(((pt + 0.05) / 10.0) as i64)
        },
        Rotation => {
            let angle = get(A::Rotation)?;
            let degrees = angle
                .strip_suffix("deg")
                .unwrap_or(angle)
                .parse::<i64>()
                .ok()?;
            Value::Int(match degrees {
                0..=90 => degrees,
                270..=359 => 450 - degrees,
                _ => return None,
            })
        },
        Shrink => Value::Bool(get(A::Shrink)?.parse().ok()?),
        Underline => Value::Token(if !style.solid_underline()? {
            "none"
        } else if get(A::UnderlineType) == Some("double") {
            "double"
        } else {
            "single"
        }),
        Strike => Value::Bool(get(A::Strike)? != "none"),
        Sub | Super => Value::Bool(position(get(A::Position)?)? == if key == Sub { -1 } else { 1 }),
        NumberFormat => Value::Text(style.number_format()?.into()),
        _ => return None,
    })
}
