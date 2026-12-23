//! Shared units for direct OfficeArt properties on shapes, frames and cells.

pub(super) mod background;
pub(super) mod bitmap;
mod gradient;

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

// [MS-ODRAW] 2.3.13.6–7 store Cartesian EMUs. Use the same rounding
// for both edits and the search for a compact polar representation.
fn shadow_offsets(angle: f64, points: f64) -> Option<[i32; 2]> {
    let (sin, cos) = angle.to_radians().sin_cos();
    let offsets = [cos, sin].map(|v| (points * 12_700.0 * v).round());
    offsets
        .iter()
        .all(|v| (f64::from(i32::MIN)..=f64::from(i32::MAX)).contains(v))
        .then(|| offsets.map(|v| v as i32))
}

fn rounded(value: f64, places: u32) -> f64 {
    let scale = f64::from(10_u32.pow(places));
    (value * scale).round() / scale
}

fn shadow_polar(offsets: [i32; 2]) -> (f64, f64) {
    let [x, y] = offsets.map(f64::from);
    let angle = y.atan2(x).to_degrees().rem_euclid(360.0);
    let points = x.hypot(y) / 12_700.0;
    // Minimize the total decimal places jointly. At the largest i32
    // offsets, eight places in degrees and five in points together
    // introduce less than half an EMU of error on either axis.
    for total in 0_u32..=13 {
        for a in total.saturating_sub(5)..=total.min(8) {
            let direction = rounded(angle, a);
            let distance = rounded(points, total - a);
            if shadow_offsets(direction, distance) == Some(offsets) {
                return (direction, distance);
            }
        }
    }
    (angle, points)
}

fn shadow_percent(raw: i32) -> f64 {
    let percent = f64::from(raw) * 100.0 / 65536.0;
    // A thousandth of a percent is finer than one 16.16 step ([MS-ODRAW] 2.3.13.5).
    (0..=3)
        .map(|n| rounded(percent, n))
        .find(|&v| fixed(v, 100.0).ok() == Some(raw))
        .unwrap_or(percent)
}

fn shadow_color(text: &str) -> Result<(Change, Option<u8>)> {
    use crate::value::{Base, Scheme};
    use litchi_ppt::theme::{COLOR_SLOTS, SLIDE_SCHEME_SLOTS};

    // OfficeCLI shadow hex always ends in alpha, even without a leading #.
    let text = text.trim();
    let hex = text.strip_prefix('#').unwrap_or(text);
    if hex.len() == 8 && hex.bytes().all(|b| b.is_ascii_hexdigit()) {
        let [r, g, b, a] = u32::from_str_radix(hex, 16)
            .map_err(|_| invalid())?
            .to_be_bytes();
        return Ok((Change::Shadow(Some([r, g, b])), Some(a)));
    }
    let color = Color::parse(text, ColorContext::Drawing).map_err(|_| invalid())?;
    if !color.transforms().is_empty() {
        return Err(invalid());
    }
    let role = match color.base() {
        Base::Rgb(c) => {
            return Ok((
                Change::Shadow(Some([c.red(), c.green(), c.blue()])),
                (c.alpha() != 255).then_some(c.alpha()),
            ));
        },
        Base::Scheme(Scheme::Background1) => "lt1",
        Base::Scheme(Scheme::Text1) => "dk1",
        Base::Scheme(Scheme::Background2) => "lt2",
        Base::Scheme(Scheme::Text2) => "dk2",
        Base::Scheme(scheme) => scheme.drawing_token(),
        _ => return Err(invalid()),
    };
    let index = COLOR_SLOTS
        .iter()
        .position(|&name| name == role)
        .ok_or_else(invalid)?;
    Ok((Change::ShadowScheme(SLIDE_SCHEME_SLOTS[index]), None))
}

// [MS-ODRAW] 2.3.13.22 recommends ignoring shadowSoftness.
fn shadow(changes: &mut Vec<Change>, text: &str) -> Result<Change> {
    if text.eq_ignore_ascii_case("true") {
        return Ok(Change::Shadow(Some([0; 3])));
    }
    if text.eq_ignore_ascii_case("none") {
        return Ok(Change::Shadow(None));
    }
    let mut parts = text.split('-');
    let (color, alpha) = shadow_color(parts.next().ok_or_else(invalid)?)?;
    if let Some(blur) = parts.next() {
        let mut number =
            || crate::value::parse_number(parts.next().ok_or_else(invalid)?).map_err(|_| invalid());
        let angle = number()?;
        let distance = number()?;
        let opacity = number()?;
        if crate::value::parse_number(blur).map_err(|_| invalid())? != 0.0 {
            return Err(Error::new(
                Code::UnsupportedCapability,
                "PPT offset shadows require zero blur",
            ));
        }
        if !(0.0..=360.0).contains(&angle)
            || distance < 0.0
            || !(0.0..=100.0).contains(&opacity)
            || parts.next().is_some()
        {
            return Err(invalid());
        }
        let [x, y] = shadow_offsets(angle, distance).ok_or_else(invalid)?;
        push(changes, Change::Scalar(Id::ShadowOffsetX, x))?;
        push(changes, Change::Scalar(Id::ShadowOffsetY, y))?;
        push(
            changes,
            Change::Scalar(Id::ShadowOpacity, fixed(opacity, 100.0)?),
        )?;
    } else if let Some(alpha) = alpha {
        push(
            changes,
            Change::Scalar(Id::ShadowOpacity, fixed(f64::from(alpha), 255.0)?),
        )?;
    }
    Ok(color)
}

pub(super) fn border(
    edge: litchi_ppt::slide_order::TableEdge,
    value: Option<Scalar<'_>>,
) -> Result<Change> {
    let Some(Scalar::Text(text)) = value else {
        return Err(invalid());
    };
    if text.trim().eq_ignore_ascii_case("none") {
        return Ok(Change::TableBorder(edge, None));
    }
    let dash = |token: &str| {
        DASH.values()
            .iter()
            .position(|v| v.eq_ignore_ascii_case(token))
    };
    let (width, style, color) = if text.contains(';') {
        let mut parts = text.split(';').map(str::trim);
        let kind = parts.next().ok_or_else(invalid)?;
        let eighths = parts
            .next()
            .and_then(|v| v.parse::<u32>().ok())
            .ok_or_else(invalid)?;
        let color = parts.next();
        let style = match parts.next().unwrap_or(kind) {
            "single" => 0,
            "dashed" => 6,
            "dotted" => 5,
            token => dash(token).ok_or_else(invalid)?,
        };
        if parts.next().is_some() {
            return Err(invalid());
        }
        ((i64::from(eighths) * 12700 + 4) / 8, style, color)
    } else {
        let mut parts = text.split_whitespace();
        let width = Length::parse_in(
            parts.next().ok_or_else(invalid)?,
            crate::value::LengthContext::LineWidth,
        )
        .map_err(|_| invalid())?
        .emu();
        let next = parts.next();
        let style = next.and_then(dash);
        let color = if style.is_some() { parts.next() } else { next };
        if parts.next().is_some() {
            return Err(invalid());
        }
        (width, style.unwrap_or(0), color)
    };
    if !(0..=20_116_800).contains(&width) {
        return Err(invalid());
    }
    let rgb = paint(color.unwrap_or("000000"))?.ok_or_else(invalid)?;
    Ok(Change::TableBorder(
        edge,
        Some((rgb, width as i32, style as u8)),
    ))
}

pub(super) fn admit(
    changes: &mut Vec<Change>,
    key: &str,
    value: Option<Scalar<'_>>,
    limit: usize,
) -> Result<()> {
    use Change::*;
    let dimension = |len: Length| {
        i32::try_from(super::write::master_from_emu(len.emu(), "table")?)
            .ok()
            .filter(|&n| n > 0)
            .ok_or_else(invalid)
    };
    let next = match (key, value.ok_or_else(invalid)?) {
        ("rowHeight", crate::value::Scalar::Length(len)) => RowHeight(dimension(len)?),
        ("colWidths", crate::value::Scalar::Text(s)) => {
            let mut widths = Vec::new();
            for width in s.split([',', ';']) {
                if widths.len() >= litchi_ppt::writer::MAX_TABLE_DIMENSION {
                    return Err(invalid());
                }
                widths.push(dimension(
                    Length::parse_in(width.trim(), crate::value::LengthContext::Emu)
                        .map_err(|_| invalid())?,
                )?);
            }
            ColumnWidths(widths)
        },
        ("name", crate::value::Scalar::Text(s)) => Name(s.to_owned()),
        ("alt", crate::value::Scalar::Text(s)) => Description(s.to_owned()),
        ("hidden", crate::value::Scalar::Bool(b)) => Hidden(b),
        ("keepAspect", crate::value::Scalar::Bool(b)) => LockAspect(b),
        ("autoFit", crate::value::Scalar::Token(t)) => FitShapeToText(t == "shape"),
        ("shadow", crate::value::Scalar::Text(s)) => shadow(changes, s)?,
        ("image", crate::value::Scalar::Text(s)) if s.trim().eq_ignore_ascii_case("none") => {
            ClearImage
        },
        ("pattern", crate::value::Scalar::Text(s)) if s.trim().eq_ignore_ascii_case("none") => {
            ClearPattern
        },
        ("gradient", crate::value::Scalar::Text(s)) if s.trim().eq_ignore_ascii_case("none") => {
            ClearGradient
        },
        ("gradient", crate::value::Scalar::Text(s)) => gradient::parse(s, false)?,
        ("image", crate::value::Scalar::Text(s)) => bitmap::image(s, limit)?,
        ("pattern", crate::value::Scalar::Text(s)) => bitmap::pattern(s)?,
        ("fill", crate::value::Scalar::Text(s)) if s.eq_ignore_ascii_case("image") => KeepImage,
        ("fill", crate::value::Scalar::Text(s)) => Fill(paint(s)?),
        ("line" | "color", crate::value::Scalar::Text(s)) => Line(paint(s)?),
        ("geometry", crate::value::Scalar::Text(s)) => {
            Preset(super::node::visual::preset(s).ok_or_else(invalid)?)
        },
        ("margin", crate::value::Scalar::Text(s)) => {
            let len = Length::parse(s).map_err(|_| invalid())?;
            return admit(
                changes,
                "padding",
                Some(crate::value::Scalar::Length(len)),
                limit,
            );
        },
        ("valign", crate::value::Scalar::Text(s)) => {
            return admit(
                changes,
                key,
                Some(crate::value::Scalar::Token(
                    VERTICAL.parse(s).map_err(|_| invalid())?,
                )),
                limit,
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
    if (matches!(change, Change::Fill(_) | Change::KeepImage) || change.is_shape_fill())
        && changes
            .iter()
            .any(|c| matches!(c, Change::Fill(_) | Change::KeepImage) || c.is_shape_fill())
    {
        return Err(Error::new(
            Code::InvalidArgument,
            "choose one shape fill, gradient, pattern or image",
        ));
    }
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

// LibreOffice reads fillColor and fillBackColor even when a shade
// array is present. An equal stop list may have to repair those values.
pub(super) fn stale_shade(node: &super::node::Node<'_>) -> Result<bool> {
    let (Some(position), Some(shape)) = (node.slide(), node.shape()) else {
        return Ok(false);
    };
    let reader = node.file().reader()?;
    let Some(slide) = reader.slide_at(position.get())? else {
        return Ok(false);
    };
    Ok(node
        .file()
        .0
        .styles
        .read(&slide, shape.id(), reader)?
        .stale_shade)
}

pub(super) fn read(
    props: &Props<'_>,
    defaults: &litchi_ppt::slide_order::DrawingDefaults,
) -> Vec<(&'static str, Value<'static>)> {
    let mut values = Vec::new();
    if let Some(shade) = Change::read_gradient(props, defaults)
        && let Some(value) = gradient::format(&shade)
    {
        values.push(("gradient", Value::Text(value.into())));
    }
    for (key, id, unit) in PROPERTIES {
        let raw = if *id == Id::FillOpacity {
            defaults.uniform_opacity(props)
        } else {
            props.get_int(*id).or_else(|| defaults.scalar(*id))
        };
        let Some(n) = raw else {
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
            let (angle, distance) = shadow_polar([
                scalar(Id::ShadowOffsetX, 25_400),
                scalar(Id::ShadowOffsetY, 25_400),
            ]);
            let opacity = shadow_percent(scalar(Id::ShadowOpacity, 65536));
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

#[test]
fn shadow_decimals_recover_native_offsets_and_opacity() {
    for x in [i32::MIN, -25_400, 0, 1, 54_993, i32::MAX] {
        for y in [i32::MIN, -1, 0, 25_400, 31_750, i32::MAX] {
            let (angle, distance) = shadow_polar([x, y]);
            assert_eq!(shadow_offsets(angle, distance), Some([x, y]));
        }
    }
    for opacity in 0..=65_536 {
        assert_eq!(fixed(shadow_percent(opacity), 100.0).unwrap(), opacity);
    }
}
