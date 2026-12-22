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
    &[("dblstrike", 1), ("nostrike", 2), ("sngstrike", 0)],
);
static CAPS: Tokens = Tokens::new("cap", &["all", "small", "none"], &[]);
static DIRECTION: Tokens = Tokens::new("direction", &["ltr", "rtl"], &[]);
static ALIGN: Tokens = Tokens::new(
    "alignment",
    &["left", "center", "right", "justify", "start", "end"],
    &[],
);

type Property = (Attr, PropSpec);

const fn prop(attr: Attr, name: &'static str, ty: ValueType) -> Property {
    (attr, PropSpec::new(name, ty))
}

// Each target uses a contiguous slice. Language belongs to all three.
const LENGTH: ValueType = ValueType::Length(LengthSpec::POSITION);
pub(super) static PROPERTIES: &[Property] = &[
    prop(Attr::Left, "marginLeft", LENGTH),
    prop(Attr::Right, "marginRight", LENGTH),
    prop(Attr::Indent, "indent", LENGTH),
    prop(Attr::Align, "align", ValueType::Token(&ALIGN)),
    prop(Attr::WritingMode, "direction", ValueType::Token(&DIRECTION)),
    prop(Attr::LineHeight, "lineSpacing", ValueType::Text),
    prop(Attr::Before, "spaceBefore", LENGTH),
    prop(Attr::After, "spaceAfter", LENGTH),
    prop(Attr::Language, "lang", ValueType::Text),
    prop(Attr::Strike, "strike", ValueType::Token(&STRIKE)),
    prop(
        Attr::Highlight,
        "highlight",
        ValueType::Color(ColorContext::Word),
    ),
    prop(Attr::Transform, "cap", ValueType::Token(&CAPS)),
    prop(Attr::Spacing, "spacing", ValueType::Number),
    prop(Attr::Kerning, "kerning", ValueType::Bool),
    prop(Attr::Asian, "font.ea", ValueType::Text),
    prop(Attr::Complex, "font.cs", ValueType::Text),
    prop(Attr::Latin, "font.latin", ValueType::Text),
    prop(Attr::Position, "baseline", ValueType::Text),
    prop(Attr::Position, "superscript", ValueType::Bool),
    prop(Attr::Position, "subscript", ValueType::Bool),
];

const LANGUAGE: usize = 8;
pub(super) static PARAGRAPH: &[Property] = PROPERTIES.split_at(LANGUAGE + 1).0;
pub(super) static SHAPE: &[Property] = PROPERTIES.split_at(PROPERTIES.len() - 3).0.split_at(3).1;
pub(super) static RUN: &[Property] = PROPERTIES.split_at(LANGUAGE).1;

pub(super) fn reads_style(props: &crate::props::Props<'_>) -> bool {
    props.iter().any(|(key, _)| {
        key.as_str().eq_ignore_ascii_case("textDirection")
            || PROPERTIES
                .iter()
                .any(|(_, spec)| key.as_str().eq_ignore_ascii_case(spec.name))
    })
}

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
            let mut tag = lang.to_owned();
            for part in [Attr::Script, Attr::Country] {
                if let Some(value) = get(part).filter(|s| *s != "none") {
                    tag.push('-');
                    tag.push_str(value);
                }
            }
            text(tag)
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
            // Impress maps both attributes to one case setting. Apply
            // the reset first so the selected capitalization wins.
            if s == "all" {
                put(Attr::Variant, "normal");
                put(attr, "uppercase");
            } else {
                put(attr, "none");
                put(
                    Attr::Variant,
                    if s == "small" { "small-caps" } else { "normal" },
                );
            }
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
            let mut parts = lang.split('-');
            put(attr, parts.next().unwrap_or_default());
            let mut country = parts.next();
            if let Some(script) = country.filter(|s| s.len() == 4) {
                put(Attr::Script, script);
                country = parts.next();
            }
            if parts.next().is_some() {
                return Err(invalid());
            }
            put(Attr::Country, country.unwrap_or("none"));
        },
        (Attr::Spacing, Scalar::Number(n)) => {
            let raw = format!("{n}pt");
            if !Length::parse(&raw).is_ok_and(|value| value.points() == n) {
                return Err(invalid());
            }
            put(attr, &raw);
        },
        (Attr::Kerning, Scalar::Bool(on)) => put(attr, if on { "true" } else { "false" }),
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
