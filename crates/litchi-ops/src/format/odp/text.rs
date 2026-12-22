//! Paragraph layout and character formatting shared by shapes and text nodes.
use std::borrow::Cow;

use crate::node::{Value, spec::PropSpec};
use crate::value::{Color, ColorContext, Length, LengthSpec, Scalar, Tokens, ValueType};
use crate::{Code, Error, Result};
use litchi_odf_common::value::{LineHeight, Percent, TextAlign, parse_color};
use litchi_odp::scene::{TextAttribute as Attr, TextProperties, TextPropertyUpdate};

static STRIKE: Tokens = Tokens::new(
    "strike",
    &["single", "double", "none"],
    &[("sngStrike", 0), ("dblStrike", 1), ("noStrike", 2)],
);
static CAPS: Tokens = Tokens::new("cap", &["all", "small", "none"], &[]);
static DIRECTION: Tokens = Tokens::new("direction", &["ltr", "rtl"], &[]);
static ALIGN: Tokens = Tokens::new(
    "alignment",
    &["left", "center", "right", "justify", "start", "end"],
    &[],
);

// The overlapping slices share a single property table. Language is
// available on all three targets.
pub(super) static PROPERTIES: &[(Attr, PropSpec)] = &[
    (
        Attr::Left,
        PropSpec::new("marginLeft", ValueType::Length(LengthSpec::POSITION)),
    ),
    (
        Attr::Right,
        PropSpec::new("marginRight", ValueType::Length(LengthSpec::POSITION)),
    ),
    (
        Attr::Indent,
        PropSpec::new("indent", ValueType::Length(LengthSpec::POSITION)),
    ),
    (
        Attr::Align,
        PropSpec::new("align", ValueType::Token(&ALIGN)),
    ),
    (
        Attr::WritingMode,
        PropSpec::new("direction", ValueType::Token(&DIRECTION)),
    ),
    (
        Attr::LineHeight,
        PropSpec::new("lineSpacing", ValueType::Text),
    ),
    (
        Attr::Before,
        PropSpec::new("spaceBefore", ValueType::Length(LengthSpec::POSITION)),
    ),
    (
        Attr::After,
        PropSpec::new("spaceAfter", ValueType::Length(LengthSpec::POSITION)),
    ),
    (Attr::Language, PropSpec::new("lang", ValueType::Text)),
    (
        Attr::Strike,
        PropSpec::new("strike", ValueType::Token(&STRIKE)),
    ),
    (
        Attr::Highlight,
        PropSpec::new("highlight", ValueType::Color(ColorContext::Word)),
    ),
    (
        Attr::Transform,
        PropSpec::new("cap", ValueType::Token(&CAPS)),
    ),
    (Attr::Spacing, PropSpec::new("spacing", ValueType::Number)),
    (Attr::Kerning, PropSpec::new("kerning", ValueType::Bool)),
    (Attr::Asian, PropSpec::new("font.ea", ValueType::Text)),
    (Attr::Complex, PropSpec::new("font.cs", ValueType::Text)),
    (Attr::Latin, PropSpec::new("font.latin", ValueType::Text)),
    (Attr::Position, PropSpec::new("baseline", ValueType::Text)),
    (
        Attr::Position,
        PropSpec::new("superscript", ValueType::Bool),
    ),
    (Attr::Position, PropSpec::new("subscript", ValueType::Bool)),
];

pub(super) static PARAGRAPH: &[(Attr, PropSpec)] = PROPERTIES.split_at(9).0;
pub(super) static SHAPE: &[(Attr, PropSpec)] = PROPERTIES.split_at(17).0.split_at(3).1;
pub(super) static RUN: &[(Attr, PropSpec)] = PROPERTIES.split_at(8).1;

pub(super) fn read(p: &TextProperties, key: &str) -> Option<Value<'static>> {
    let &(attr, _) = PROPERTIES.iter().find(|(_, spec)| spec.name == key)?;
    let get = |k| p.attribute(k);
    let raw = get(attr);
    let token = |s| Some(Value::Token(s));
    let text = |s| Some(Value::Text(Cow::Owned(s)));
    match attr {
        Attr::Align => token(TextAlign::parse(raw?)?.as_str()),
        Attr::WritingMode => token(match raw? {
            "lr" | "lr-tb" => "ltr",
            "rl" | "rl-tb" => "rtl",
            _ => return None,
        }),
        Attr::LineHeight => text(raw?.parse::<LineHeight>().ok()?.to_string()),
        Attr::Left | Attr::Right | Attr::Indent | Attr::Before | Attr::After => {
            Length::parse(raw?).ok().map(Value::Length)
        },
        Attr::Strike => token(match (raw, get(Attr::StrikeType)) {
            (Some("none"), _) | (_, Some("none")) => "none",
            (Some("solid"), Some("double")) => "double",
            (Some("solid"), Some("single") | None) => "single",
            _ => return None,
        }),
        Attr::Highlight => {
            let c = parse_color(raw?).ok()?;
            Some(Value::Color(Color::rgb(c.red(), c.green(), c.blue())))
        },
        Attr::Transform => token(match (raw, get(Attr::Variant)) {
            (Some("uppercase"), None | Some("normal")) => "all",
            (None | Some("none"), Some("small-caps")) => "small",
            (Some("none"), None | Some("normal")) | (None, Some("normal")) => "none",
            _ => return None,
        }),
        Attr::Position => {
            let offset = raw?.split_whitespace().next()?;
            let sign = match offset {
                "super" => 1.,
                "sub" => -1.,
                other => other.parse::<Percent>().ok()?.value(),
            };
            match key {
                "superscript" => Some(Value::Bool(sign > 0.)),
                "subscript" => Some(Value::Bool(sign < 0.)),
                _ => text(offset.to_owned()),
            }
        },
        Attr::Language => {
            if let Some(tag) = get(Attr::LanguageTag) {
                return text(tag.to_owned());
            }
            let lang = raw?.trim();
            if lang == "none" {
                return None;
            }
            text(match get(Attr::Country) {
                Some(country) if country != "none" => format!("{lang}-{country}"),
                _ => lang.to_owned(),
            })
        },
        Attr::Spacing => Value::number(if raw? == "normal" {
            0.
        } else {
            Length::parse(raw?).ok()?.points()
        }),
        Attr::Kerning => Some(Value::Bool(match raw? {
            "true" | "1" => true,
            "false" | "0" => false,
            _ => return None,
        })),
        Attr::Latin => text(p.font()?.to_owned()),
        Attr::Asian | Attr::Complex => {
            let face = if attr == Attr::Asian {
                Attr::AsianName
            } else {
                Attr::ComplexName
            };
            text(get(face).or(raw)?.trim_matches(['\'', '"']).to_owned())
        },
        _ => None,
    }
}

pub(super) fn stage(
    update: &mut TextPropertyUpdate,
    attr: Attr,
    key: &str,
    value: Scalar<'_>,
) -> Result<()> {
    let invalid = || Error::new(Code::InvalidValue, "invalid ODP text property value");
    let start = update.attributes.len();
    let mut put = |attr, s: &str| update.attributes.push((attr, s.to_owned()));
    match (attr, value) {
        (Attr::Strike, Scalar::Token(s)) => {
            put(attr, if s == "none" { "none" } else { "solid" });
            put(Attr::StrikeType, s);
        },
        (Attr::Transform, Scalar::Token(s)) => {
            put(attr, if s == "all" { "uppercase" } else { "none" });
            put(
                Attr::Variant,
                if s == "small" { "small-caps" } else { "normal" },
            );
        },
        (Attr::Position, _) => {
            let pos = match value {
                Scalar::Bool(false) | Scalar::Text("none" | "false") => "0% 100%",
                Scalar::Bool(true) if key == "subscript" => "sub 58%",
                Scalar::Bool(true) | Scalar::Text("super") => "super 58%",
                Scalar::Text("sub") => "sub 58%",
                Scalar::Text(s) if s.parse::<Percent>().is_ok() => s,
                _ => return Err(invalid()),
            };
            put(attr, pos);
        },
        (Attr::Language, Scalar::Text(lang)) => {
            let (language, country) = lang.split_once('-').unwrap_or((lang, "none"));
            put(attr, language);
            put(Attr::Country, country);
        },
        (Attr::Spacing, Scalar::Number(n)) if n.is_finite() => put(attr, &format!("{n}pt")),
        (Attr::Kerning, Scalar::Bool(on)) => put(attr, if on { "true" } else { "false" }),
        (Attr::Latin, Scalar::Text(font)) => {
            if update.font.is_some() {
                return Err(invalid());
            }
            update.font = Some(font.to_owned());
        },
        (Attr::Asian | Attr::Complex, Scalar::Text(font)) => put(attr, font),
        (Attr::Highlight, Scalar::Color(c)) => put(attr, &super::write::rgb(c)?.to_hex_string()),
        (Attr::Align, Scalar::Token(s)) => put(attr, s),
        (Attr::WritingMode, Scalar::Token(s)) => {
            put(attr, if s == "rtl" { "rl-tb" } else { "lr-tb" })
        },
        (Attr::LineHeight, Scalar::Text(s)) => {
            let height = if let Ok(n) = s.strip_suffix('x').unwrap_or(s).parse::<f64>() {
                LineHeight::Percent(Percent::new(n * 100.).map_err(|_| invalid())?)
            } else {
                s.parse::<LineHeight>().map_err(|_| invalid())?
            };
            put(attr, &height.to_string());
        },
        (_, Scalar::Length(n)) => put(attr, &super::super::odf_odp::odf_length(n)),
        _ => return Err(invalid()),
    }
    if update.attributes[start..]
        .iter()
        .any(|(key, value)| !key.accepts(value))
    {
        return Err(invalid());
    }
    Ok(())
}
