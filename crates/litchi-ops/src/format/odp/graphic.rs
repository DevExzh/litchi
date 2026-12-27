//! Direct graphic properties of ODP shapes and text frames.

pub(super) mod fill;
pub(super) mod outline;
pub(super) mod rect;
use super::super::odf_units::odf_length;
use super::super::outline::{LINE_DASH, LINE_END};
use crate::node::{Value, spec::PropSpec};
use crate::value::{
    Base, Color, ColorContext, Length, LengthContext, LengthSpec, Scalar, Tokens, ValueType,
};
use crate::{Code, Error, Result};
use litchi_odf_common::drawing::GraphicAttribute as Attr;
use litchi_odp::scene::parts::GraphicProperties;
use std::borrow::Cow;

pub(super) static VALIGN: Tokens = Tokens::new(
    "vertical alignment",
    &["top", "center", "bottom"],
    &[("middle", 1)],
);
static FIT: Tokens = Tokens::new("text autofit", &["none", "shape"], &[("resize", 1)]);
static CAP: Tokens = Tokens::new(
    "stroke cap",
    &["flat", "round", "square"],
    &[("butt", 0), ("rnd", 1), ("sq", 2)],
);

static ORIENTATION: Tokens = Tokens::new(
    "text orientation",
    &["horizontal", "eaVert"],
    &[("horz", 0), ("vertical", 1)],
);

pub(super) static SHAPE: &[(Attr, PropSpec)] = &[
    (Attr::Fill, PropSpec::new("fill", ValueType::Text)),
    (Attr::Opacity, PropSpec::new("opacity", ValueType::Number)),
    (Attr::Stroke, PropSpec::new("line", ValueType::Text)),
    (
        Attr::StrokeWidth,
        PropSpec::new("lineWidth", ValueType::Length(LengthSpec::LINE_WIDTH)),
    ),
    (
        Attr::StrokeOpacity,
        PropSpec::new("lineOpacity", ValueType::Number),
    ),
    (
        Attr::StrokeLineCap,
        PropSpec::new("lineCap", ValueType::Token(&CAP)),
    ),
    (
        Attr::StrokeLineJoin,
        PropSpec::new("lineJoin", ValueType::Text),
    ),
    (
        Attr::StrokeDash,
        PropSpec::new("lineDash", ValueType::Token(&LINE_DASH)),
    ),
    (
        Attr::MarkerStart,
        PropSpec::new("headEnd", ValueType::Token(&LINE_END)),
    ),
    (
        Attr::MarkerEnd,
        PropSpec::new("tailEnd", ValueType::Token(&LINE_END)),
    ),
    (
        Attr::MarkerStartWidth,
        PropSpec::new("headEndWidth", ValueType::Length(LengthSpec::LINE_WIDTH)),
    ),
    (
        Attr::MarkerEndWidth,
        PropSpec::new("tailEndWidth", ValueType::Length(LengthSpec::LINE_WIDTH)),
    ),
    (
        Attr::StrokeDash,
        PropSpec::new("lineDashPattern", ValueType::Text),
    ),
    (Attr::Shadow, PropSpec::new("shadow", ValueType::Text)),
    (
        Attr::TextareaVerticalAlign,
        PropSpec::new("valign", ValueType::Token(&VALIGN)),
    ),
    (
        Attr::AutoGrowHeight,
        PropSpec::new("autoFit", ValueType::Token(&FIT)),
    ),
    (
        Attr::WritingMode,
        PropSpec::new("textDirection", ValueType::Token(&ORIENTATION)),
    ),
    (Attr::WrapOption, PropSpec::new("wrap", ValueType::Bool)),
    (Attr::Padding, PropSpec::new("margin", ValueType::Text)),
    (
        Attr::FillGradientName,
        PropSpec::new("gradient", ValueType::Text),
    ),
    (
        Attr::FillHatchName,
        PropSpec::new("pattern", ValueType::Text),
    ),
    (Attr::FillImageName, PropSpec::new("image", ValueType::Text)),
    (Attr::Repeat, PropSpec::new("fillRect", ValueType::Text)),
];

pub(super) const LINE_START: usize = 2;
pub(super) static PEN: &[(Attr, PropSpec)] = SHAPE.split_at(LINE_START).1.split_at(11).0;
pub(super) static OUTLINE: &[(Attr, PropSpec)] = PEN.split_at(8).0;

// ODF 1.3 Part 3 §§17.21, 20.158, 20.167. The paint mode is separate
// from its colour. A disabled paint may retain a dormant colour.
fn paint(key: Attr) -> (Attr, &'static str, &'static str) {
    match key {
        Attr::Shadow => (Attr::ShadowColor, "visible", "hidden"),
        Attr::Stroke => (Attr::StrokeColor, "solid", "none"),
        _ => (Attr::FillColor, "solid", "none"),
    }
}

const SIDES: [Attr; 4] = [
    Attr::PaddingLeft,
    Attr::PaddingTop,
    Attr::PaddingRight,
    Attr::PaddingBottom,
];

pub(super) fn read(style: &GraphicProperties<'_>, key: Attr) -> Option<Value<'static>> {
    let value = style.get(key);
    let raw = value.as_deref();
    match key {
        Attr::Fill | Attr::Stroke | Attr::Shadow => {
            let (color, on, off) = paint(key);
            if raw == Some(off) {
                return Some(Value::Text(Cow::Borrowed("none")));
            }
            if raw.is_some_and(|mode| mode != on && !(key == Attr::Stroke && mode == "dash")) {
                return None;
            }
            let mut color = style.get(color)?;
            litchi_odf_common::value::parse_color(&color).ok()?;
            color.make_ascii_uppercase();
            Some(Value::Text(Cow::Owned(color)))
        },
        Attr::Opacity | Attr::ImageOpacity | Attr::StrokeOpacity => {
            // ODF 1.3 Part 3 §20.409 also allows a unit fraction for strokes.
            let raw = raw?;
            let number = if let Some(percent) = raw.strip_suffix('%') {
                percent.parse::<f64>().ok()? / 100.
            } else {
                raw.parse().ok()?
            };
            (0.0..=1.0)
                .contains(&number)
                .then_some(Value::Number(number))
        },
        Attr::StrokeWidth | Attr::MarkerStartWidth | Attr::MarkerEndWidth => {
            Length::parse(raw?).ok().map(Value::Length)
        },
        Attr::StrokeLineCap => CAP.get(raw?).map(Value::Token),
        Attr::StrokeLineJoin => value.map(|s| Value::Text(Cow::Owned(s))),
        Attr::TextareaVerticalAlign => VALIGN.get(raw?).map(Value::Token),
        Attr::AutoGrowHeight => match raw? {
            "true" | "1" => Some(Value::Token("shape")),
            "false" | "0"
                if style
                    .get(Attr::FitToSize)
                    .is_none_or(|s| matches!(s.as_str(), "false" | "0")) =>
            {
                Some(Value::Token("none"))
            },
            _ => None,
        },
        Attr::WrapOption => match raw? {
            "wrap" => Some(Value::Bool(true)),
            "no-wrap" => Some(Value::Bool(false)),
            _ => None,
        },
        Attr::Padding => {
            let sides = SIDES.map(|k| style.get(k).or_else(|| value.clone()));
            for side in sides.iter().flatten() {
                let length = litchi_odf_common::value::parse_length(side.trim()).ok()?;
                if length.value() < 0.0 {
                    return None;
                }
            }
            if sides.iter().all(|v| v == &sides[0]) {
                let [first, ..] = sides;
                return Some(Value::Text(Cow::Owned(first?)));
            }
            Some(Value::Text(Cow::Owned(
                sides.map(|v| v.unwrap_or_else(|| "-".into())).join(","),
            )))
        },
        _ => None,
    }
}

fn already_painted(target: Option<&super::Node<'_>>) -> Result<bool> {
    let Some(node) = target else { return Ok(false) };
    let Some(object) = node.object() else {
        return Ok(false);
    };
    let file = node.file();
    Ok(node.scene().has_stroke(
        file.content_xml()?,
        object,
        file.automatic_styles()?,
        file.common_styles()?,
    ))
}

fn percent(n: f64) -> String {
    let percent = (n * 1_000_000.0).round() / 10_000.0;
    format!("{percent}%")
}

#[inline(never)]
pub(in crate::format::odp) fn assign(out: &mut Vec<(Attr, String)>, attr: Attr, value: &str) {
    out.push((attr, value.to_owned()));
}

pub(super) fn stage(
    changes: &mut Vec<(Attr, String)>,
    target: Option<&super::Node<'_>>,
    key: Attr,
    value: Scalar<'_>,
    outline: bool,
) -> Result<()> {
    let invalid = || Error::new(Code::InvalidValue, "invalid ODP graphic property value");
    let mut put = |attr, value: &str| assign(changes, attr, value);
    match (key, value) {
        (Attr::Fill | Attr::Stroke | Attr::Shadow, Scalar::Text(s)) => {
            let (color, on, off) = paint(key);
            if s.eq_ignore_ascii_case("none") || key == Attr::Shadow && s == "false" {
                put(key, off);
            } else {
                let s = if key == Attr::Shadow && s == "true" {
                    "000000"
                } else {
                    s
                };
                let unsupported = || {
                    if key == Attr::Stroke && outline {
                        Error::new(
                            Code::UnsupportedProperty,
                            "ODP outlines require an RGB colour or none",
                        )
                    } else if key == Attr::Fill {
                        Error::new(
                            Code::UnsupportedProperty,
                            "ODP shape fill requires an RGB colour or none",
                        )
                    } else {
                        invalid()
                    }
                };
                let parsed = Color::parse(s, ColorContext::Drawing).map_err(|_| {
                    if key == Attr::Fill && super::slide::other_background(s) {
                        unsupported()
                    } else {
                        invalid()
                    }
                })?;
                let Base::Rgb(rgb) = parsed.base() else {
                    return Err(unsupported());
                };
                if !outline && key != Attr::Fill && !rgb.is_opaque()
                    || !parsed.transforms().is_empty()
                {
                    return Err(unsupported());
                }
                if key != Attr::Stroke || !already_painted(target)? {
                    put(key, on);
                }
                if !rgb.is_opaque() {
                    put(
                        color,
                        &format!("#{:02X}{:02X}{:02X}", rgb.red(), rgb.green(), rgb.blue()),
                    );
                    put(
                        if key == Attr::Fill {
                            Attr::Opacity
                        } else {
                            Attr::StrokeOpacity
                        },
                        &percent(f64::from(rgb.alpha()) / 255.),
                    );
                } else {
                    put(color, &rgb.to_string());
                }
            }
        },
        (
            Attr::StrokeWidth | Attr::MarkerStartWidth | Attr::MarkerEndWidth,
            Scalar::Length(length),
        ) => put(key, &odf_length(length)),
        (Attr::Opacity | Attr::ImageOpacity | Attr::StrokeOpacity, Scalar::Number(n)) => {
            changes.push((key, percent(n)))
        },
        (Attr::StrokeLineCap, Scalar::Token(s)) => put(key, if s == "flat" { "butt" } else { s }),
        (Attr::StrokeLineJoin, Scalar::Text(s)) => {
            if let Some((join, limit)) = s.split_once(':')
                && join.trim().eq_ignore_ascii_case("miter")
                && limit.parse::<u32>().is_ok()
            {
                return Err(Error::new(
                    Code::UnsupportedProperty,
                    "ODP cannot set a miter limit",
                ));
            }
            let join = ["round", "bevel", "miter"]
                .into_iter()
                .find(|j| s.trim().eq_ignore_ascii_case(j))
                .ok_or_else(invalid)?;
            put(key, join);
        },
        (Attr::TextareaVerticalAlign, Scalar::Token(s)) => {
            put(key, if s == "center" { "middle" } else { s })
        },
        (Attr::AutoGrowHeight, Scalar::Token(s)) => {
            put(key, if s == "shape" { "true" } else { "false" });
            put(Attr::AutoGrowWidth, "false");
            put(Attr::FitToSize, "false");
        },
        (Attr::WritingMode, Scalar::Token(mode)) => {
            if let Some(node) = target
                && let Some(object) = node.object()
            {
                let file = node.file();
                if node.scene().vertical_text(
                    file.content_xml()?,
                    object,
                    file.automatic_styles()?,
                    file.common_styles()?,
                ) == Some(mode == "eaVert")
                {
                    return Ok(());
                }
            }
            put(key, if mode == "eaVert" { "tb-rl" } else { "lr-tb" });
        },
        (Attr::WrapOption, Scalar::Bool(b)) => put(key, if b { "wrap" } else { "no-wrap" }),
        (Attr::Padding, Scalar::Text(s)) => {
            let mut parts = s.split(',');
            let four = s.contains(',');
            for side in SIDES {
                let raw = if four {
                    parts.next().ok_or_else(invalid)?
                } else {
                    s
                };
                let length = Length::parse_in(raw.trim(), LengthContext::LineWidth)
                    .map_err(|_| invalid())?;
                put(side, &odf_length(length));
            }
            if four && parts.next().is_some() {
                return Err(invalid());
            }
        },
        _ => return Err(invalid()),
    }
    Ok(())
}
