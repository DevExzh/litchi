//! Shared units for direct OfficeArt properties on shapes, frames and cells.

use crate::node::Value;
use crate::value::{Color, ColorContext, Length, Scalar, Tokens};
use crate::{Code, Error, Result};
use litchi_ppt::odraw::prop::{Id, Props};
use litchi_ppt::slide_order::DrawingChange as Change;

pub(super) static AUTO_FIT: Tokens = Tokens::new(
    "text autofit",
    &["none", "shape"],
    &[("false", 0), ("resize", 1)],
);
pub(super) static DASH: Tokens = Tokens::new(
    "line dash",
    &[
        "solid",
        "sysDash",
        "sysDot",
        "sysDashDot",
        "sysDashDotDot",
        "dot",
        "dash",
        "lgDash",
        "dashDot",
        "lgDashDot",
        "lgDashDotDot",
    ],
    &[],
);
pub(super) static JOIN: Tokens = Tokens::new("line join", &["bevel", "miter", "round"], &[]);
pub(super) static CAP: Tokens = Tokens::new("line cap", &["round", "square", "flat"], &[]);
pub(super) static ARROW: Tokens = Tokens::new(
    "arrowhead",
    &["none", "triangle", "stealth", "diamond", "oval", "arrow"],
    &[],
);
pub(super) static COMPOUND: Tokens = Tokens::new(
    "compound line",
    &["sng", "dbl", "thickThin", "thinThick", "tri"],
    &[],
);
pub(super) static VERTICAL: Tokens = Tokens::new(
    "vertical alignment",
    &["top", "center", "bottom"],
    &[("middle", 1)],
);
pub(super) static FLOW: Tokens = Tokens::new(
    "text direction",
    &["horizontal", "vertical90", "vertical270"],
    &[],
);

enum Unit {
    Token(&'static Tokens),
    Fixed(f64),
    Length,
    Brightness,
    Contrast,
    Wrap,
}
use Unit::{Fixed, Token};
static PROPERTIES: &[(&str, Id, Unit)] = &[
    ("lineDash", Id::LineDashing, Token(&DASH)),
    ("lineJoin", Id::LineJoinStyle, Token(&JOIN)),
    ("lineCap", Id::LineEndCapStyle, Token(&CAP)),
    ("headEnd", Id::LineStartArrowhead, Token(&ARROW)),
    ("tailEnd", Id::LineEndArrowhead, Token(&ARROW)),
    ("cmpd", Id::LineStyle, Token(&COMPOUND)),
    ("valign", Id::AnchorText, Token(&VERTICAL)),
    ("textDirection", Id::TextFlow, Token(&FLOW)),
    ("wrap", Id::WrapText, Unit::Wrap),
    ("rotation", Id::Rotation, Fixed(1.0)),
    ("miterLimit", Id::LineMiterLimit, Fixed(1.0)),
    ("opacity", Id::FillOpacity, Fixed(100.0)),
    ("lineOpacity", Id::LineOpacity, Fixed(100.0)),
    ("padding.left", Id::TextLeft, Unit::Length),
    ("padding.right", Id::TextRight, Unit::Length),
    ("padding.top", Id::TextTop, Unit::Length),
    ("padding.bottom", Id::TextBottom, Unit::Length),
    ("cropLeft", Id::BlipCropFromLeft, Fixed(100.0)),
    ("cropTop", Id::BlipCropFromTop, Fixed(100.0)),
    ("cropRight", Id::BlipCropFromRight, Fixed(100.0)),
    ("cropBottom", Id::BlipCropFromBottom, Fixed(100.0)),
    ("brightness", Id::PictureBrightness, Unit::Brightness),
    ("contrast", Id::PictureContrast, Unit::Contrast),
    ("lineWidth", Id::LineWidth, Unit::Length),
];
const INSETS: [Id; 4] = [Id::TextLeft, Id::TextTop, Id::TextRight, Id::TextBottom];
const CROP: [Id; 4] = [
    Id::BlipCropFromLeft,
    Id::BlipCropFromTop,
    Id::BlipCropFromRight,
    Id::BlipCropFromBottom,
];

fn invalid() -> Error {
    Error::new(
        Code::InvalidValue,
        "invalid or unrepresentable PPT drawing property",
    )
}
fn fixed(n: f64, scale: f64) -> Result<i32> {
    let v = (n * 65536.0 / scale).round();
    if !(f64::from(i32::MIN)..=f64::from(i32::MAX)).contains(&v) {
        return Err(invalid());
    }
    Ok(v as i32)
}
pub(super) fn paint(text: &str) -> Result<Option<[u8; 3]>> {
    if text.eq_ignore_ascii_case("none") {
        return Ok(None);
    }
    let color = Color::parse(text, ColorContext::Drawing).map_err(|_| invalid())?;
    if !color.transforms().is_empty() {
        return Err(invalid());
    }
    match color.base() {
        crate::value::Base::Rgb(c) if c.alpha() == 255 => Ok(Some([c.red(), c.green(), c.blue()])),
        _ => Err(invalid()),
    }
}

// [MS-ODRAW] 2.3.13.5–7 store opacity in 16.16 and the displacement
// as signed EMUs. Section 2.3.13.22 recommends ignoring shadowSoftness.
fn shadow(changes: &mut Vec<Change>, text: &str) -> Result<Change> {
    if text.eq_ignore_ascii_case("true") {
        return Ok(Change::Shadow(Some([0; 3])));
    }
    let mut parts = text.split('-');
    let rgb = paint(parts.next().ok_or_else(invalid)?)?;
    if let Some(blur) = parts.next() {
        let mut number =
            || crate::value::parse_number(parts.next().ok_or_else(invalid)?).map_err(|_| invalid());
        let angle = number()?;
        let distance = number()? * 12_700.0;
        let opacity = number()?;
        if crate::value::parse_number(blur).map_err(|_| invalid())? != 0.0 {
            return Err(Error::new(
                Code::UnsupportedCapability,
                "PPT offset shadows require zero blur",
            ));
        }
        if rgb.is_none()
            || !(0.0..=360.0).contains(&angle)
            || !(0.0..=f64::from(i32::MAX)).contains(&distance)
            || !(0.0..=100.0).contains(&opacity)
            || parts.next().is_some()
        {
            return Err(invalid());
        }
        let (sin, cos) = angle.to_radians().sin_cos();
        push(
            changes,
            Change::Scalar(Id::ShadowOffsetX, (distance * cos).round() as i32),
        )?;
        push(
            changes,
            Change::Scalar(Id::ShadowOffsetY, (distance * sin).round() as i32),
        )?;
        push(
            changes,
            Change::Scalar(Id::ShadowOpacity, fixed(opacity, 100.0)?),
        )?;
    }
    Ok(Change::Shadow(rgb))
}

pub(super) fn admit(changes: &mut Vec<Change>, key: &str, value: Option<Scalar<'_>>) -> Result<()> {
    use Change::*;
    let next = match (key, value.ok_or_else(invalid)?) {
        ("name", crate::value::Scalar::Text(s)) => Name(s.to_owned()),
        ("alt", crate::value::Scalar::Text(s)) => Description(s.to_owned()),
        ("hidden", crate::value::Scalar::Bool(b)) => Hidden(b),
        ("keepAspect", crate::value::Scalar::Bool(b)) => LockAspect(b),
        ("autoFit", crate::value::Scalar::Token(t)) => FitShapeToText(t == "shape"),
        ("shadow", crate::value::Scalar::Text(s)) => shadow(changes, s)?,
        ("fill", crate::value::Scalar::Text(s)) => Fill(paint(s)?),
        ("line" | "color", crate::value::Scalar::Text(s)) => Line(paint(s)?),
        ("geometry", crate::value::Scalar::Text(s)) => {
            Preset(super::node::visual::preset(s).ok_or_else(invalid)?)
        },
        ("margin", crate::value::Scalar::Text(s)) => {
            let len = Length::parse(s).map_err(|_| invalid())?;
            return admit(changes, "padding", Some(crate::value::Scalar::Length(len)));
        },
        ("valign", crate::value::Scalar::Text(s)) => {
            return admit(
                changes,
                key,
                Some(crate::value::Scalar::Token(
                    VERTICAL.parse(s).map_err(|_| invalid())?,
                )),
            );
        },
        ("opacity", crate::value::Scalar::Text(s)) => {
            let n = crate::value::parse_number(s.strip_suffix('%').unwrap_or(s))
                .map_err(|_| invalid())?;
            if !(0.0..=100.0).contains(&n) {
                return Err(invalid());
            }
            Scalar(Id::FillOpacity, fixed(n, 100.0)?)
        },
        ("padding", crate::value::Scalar::Length(len)) => {
            for id in INSETS {
                push(
                    changes,
                    Scalar(id, i32::try_from(len.emu()).map_err(|_| invalid())?),
                )?;
            }
            return Ok(());
        },
        ("crop", crate::value::Scalar::Text(s)) => {
            let mut parts = s.split(',');
            for id in CROP {
                let part = parts.next().ok_or_else(invalid)?;
                let v = crate::value::parse_number(part).map_err(|_| invalid())?;
                push(changes, Scalar(id, fixed(v, 100.0)?))?;
            }
            return if parts.next().is_none() {
                Ok(())
            } else {
                Err(invalid())
            };
        },
        (_, v) => {
            let (_, id, unit) = PROPERTIES
                .iter()
                .find(|(k, _, _)| *k == key)
                .ok_or_else(invalid)?;
            let n = match (unit, v) {
                (Token(tokens), crate::value::Scalar::Token(token)) => tokens
                    .values()
                    .iter()
                    .position(|&t| t == token)
                    .ok_or_else(invalid)?
                    as i32,
                (Unit::Length, crate::value::Scalar::Length(l)) => {
                    i32::try_from(l.emu()).map_err(|_| invalid())?
                },
                (Fixed(scale), crate::value::Scalar::Number(n)) => fixed(n, *scale)?,
                (Unit::Brightness, crate::value::Scalar::Int(n)) if (-100..=100).contains(&n) => {
                    (n as f64 * 32768.0 / 100.0).round() as i32
                },
                // OfficeArt contrast is a gain. Above neutral the UI
                // percentage is reciprocal, with the endpoint saturated.
                (Unit::Contrast, crate::value::Scalar::Int(n)) if (-100..=100).contains(&n) => {
                    match n {
                        100 => i32::MAX,
                        1..=99 => (6553600.0 / (100 - n) as f64).round() as i32,
                        _ => fixed((100 + n) as f64, 100.0)?,
                    }
                },
                (Unit::Wrap, crate::value::Scalar::Bool(on)) => {
                    if on {
                        0
                    } else {
                        2
                    }
                },
                _ => return Err(invalid()),
            };
            Scalar(*id, n)
        },
    };
    push(changes, next)
}
fn push(changes: &mut Vec<Change>, change: Change) -> Result<()> {
    if let Change::Scalar(id, _) = change
        && changes
            .iter()
            .any(|item| matches!(item,Change::Scalar(k,_) if *k==id))
    {
        return Err(Error::new(
            Code::InvalidArgument,
            "overlapping PPT drawing property assignments",
        ));
    }
    changes.push(change);
    Ok(())
}

pub(super) fn read(
    props: &Props<'_>,
    defaults: &litchi_ppt::slide_order::DrawingDefaults,
) -> Vec<(&'static str, Value<'static>)> {
    let mut values = Vec::new();
    for (key, id, unit) in PROPERTIES {
        let Some(n) = props.get_int(*id).or_else(|| defaults.scalar(*id)) else {
            continue;
        };
        let v = match unit {
            Token(tokens) => tokens.values().get(n as usize).map(|t| Value::Token(t)),
            Unit::Length => Some(Value::Length(Length::from_emu(i64::from(n)))),
            Fixed(scale) if *id == Id::FillOpacity => {
                Some(Value::Text(std::borrow::Cow::Owned(format!(
                    "{}%",
                    crate::format::presentation_values::decimal(f64::from(n) * scale / 65536.0, 4)
                ))))
            },
            Fixed(scale) => Value::number(f64::from(n) * scale / 65536.0),
            Unit::Brightness if (-32768..=32768).contains(&n) => {
                Some(Value::Int((f64::from(n) * 100.0 / 32768.0).round() as i64))
            },
            Unit::Contrast if n >= 0 => {
                let gain = f64::from(n) / 65536.0;
                let percentage = if gain > 1.0 {
                    1.0 - 1.0 / gain
                } else {
                    gain - 1.0
                };
                Some(Value::Int((percentage * 100.0).round() as i64))
            },
            Unit::Brightness | Unit::Contrast => None,
            Unit::Wrap => Some(Value::Bool(n != 2)),
        };
        if let Some(v) = v {
            values.push((*key, v));
        }
    }
    if let [Some(left), Some(top), Some(right), Some(bottom)] =
        INSETS.map(|id| props.get_int(id).or_else(|| defaults.scalar(id)))
        && left == top
        && left == right
        && left == bottom
    {
        values.push(("padding", Value::Length(Length::from_emu(i64::from(left)))));
    }
    let flag = |id: Id| {
        props.get_bool(id).or_else(|| {
            defaults
                .scalar(Id::from(id.raw() | 0x3f))
                .filter(|bits| bits & 0x20000 != 0)
                .map(|bits| bits & 2 != 0)
        })
    };
    if let Some(fit) = flag(Id::FitShapeToText) {
        values.push(("autoFit", Value::Token(AUTO_FIT.values()[usize::from(fit)])));
    }
    if let Some(enabled) = flag(Id::Shadow) {
        let scalar = |id, fallback| {
            props
                .get_int(id)
                .or_else(|| defaults.scalar(id))
                .unwrap_or(fallback)
        };
        if !enabled {
            values.push(("shadow", Value::Text(std::borrow::Cow::Borrowed("none"))));
        } else if scalar(Id::ShadowType, 0) == 0
            && let Some([r, g, b]) = defaults.rgb(scalar(Id::ShadowColor, 0x0080_8080))
        {
            use crate::format::presentation_values::decimal;
            let x = f64::from(scalar(Id::ShadowOffsetX, 25_400));
            let y = f64::from(scalar(Id::ShadowOffsetY, 25_400));
            let angle = decimal(y.atan2(x).to_degrees().rem_euclid(360.0), 8);
            let distance = decimal(x.hypot(y) / 12_700.0, 6);
            let opacity = decimal(
                f64::from(scalar(Id::ShadowOpacity, 65536)) * 100.0 / 65536.0,
                4,
            );
            let color = Color::rgb(r, g, b);
            values.push((
                "shadow",
                Value::Text(std::borrow::Cow::Owned(format!(
                    "{color}-0-{angle}-{distance}-{opacity}"
                ))),
            ));
        }
    }
    if let Some(bits) = props.get_int(Id::from(0x03bf))
        && bits & 0x20000 != 0
    {
        values.push(("hidden", Value::Bool(bits & 2 != 0)));
    }
    if let Some(bits) = props.get_int(Id::from(0x007f))
        && bits & 0x800000 != 0
    {
        values.push(("keepAspect", Value::Bool(bits & 128 != 0)));
    }
    values
}
