//! Spreadsheet drawing formatting in the XLSX property vocabulary.

mod dump;
mod picture;
use super::feature_write::{Arg, invalid, rgb};
use super::features::{PictureKey, ShapeKey};
use crate::{
    Code, Error, Result,
    node::Value,
    value::{Color, ColorContext, DotNetDouble, Length, LengthContext},
};
pub(crate) use dump::{PictureItem, Pictures};
use litchi_ods::advanced::sheet_features::drawing::{Attr as A, Format};
pub(super) use picture::{Effects, Image, extent};
use std::borrow::Cow;

impl super::Ods {
    pub(super) fn standard_drawings(&self) -> bool {
        *self
            .cache()
            .drawing_prefixes
            .get_or_init(|| match self.owner() {
                super::OdsOwner::Eager { package, .. } => package.standard_drawing_prefixes(),
                _ => self
                    .format_xml()
                    .is_ok_and(litchi_ods::advanced::sheet_features::drawing::standard_prefixes),
            })
    }
}

/// Query nodes share the cached drawing, its frame metadata and style.
pub(crate) struct Frame {
    pub(super) inline: Option<std::ops::Range<usize>>,
    pub(super) role: litchi_ods::advanced::sheet_features::drawing::Role,
    pub(super) drawing: litchi_ods::advanced::sheet_features::Drawing,
    pub(super) format: Format,
    pub(super) image: Image,
}

impl ShapeKey {
    pub(super) fn attr(self) -> Option<A> {
        Some(match self {
            Self::Bold => A::Bold,
            Self::Italic => A::Italic,
            Self::Underline => A::Underline,
            Self::Font => A::Font,
            Self::Color => A::Color,
            Self::Size => A::Size,
            Self::Align => A::Align,
            Self::Valign => A::Vertical,
            Self::Margin => A::Padding,
            Self::Shadow => A::Shadow,
            _ => return None,
        })
    }
}

impl PictureKey {
    pub(super) fn attr(self) -> Option<A> {
        Some(match self {
            Self::Opacity => A::Opacity,
            Self::Brightness => A::Brightness,
            Self::Contrast => A::Contrast,
            Self::Shadow => A::Shadow,
            _ => return None,
        })
    }
}

const SIDES: [A; 4] = [A::Left, A::Top, A::Right, A::Bottom];

pub(super) fn value(format: &[(A, String)], key: A) -> Option<Value<'_>> {
    let get = |attr| {
        format
            .iter()
            .find(|(k, _)| *k == attr)
            .map(|(_, v)| v.as_str())
    };
    let raw = get(key);
    Some(match key {
        A::Bold => Value::Bool(match raw? {
            "bold" | "600" | "700" | "800" | "900" => true,
            "normal" | "100" | "200" | "300" | "400" | "500" => false,
            _ => return None,
        }),
        A::Italic => Value::Bool(match raw? {
            "italic" | "oblique" => true,
            "normal" => false,
            _ => return None,
        }),
        A::Underline => Value::Token(match (raw, get(A::UnderlineType)) {
            (Some("none"), _) | (_, Some("none")) => "none",
            (_, Some("double")) => "double",
            (Some(_), _) | (_, Some("single")) => "single",
            _ => return None,
        }),
        A::Font => Value::Text(Cow::Borrowed(raw?.trim_matches(['\'', '"']))),
        A::Color => Value::Color(Color::parse(raw?, ColorContext::Drawing).ok()?),
        A::Size => Value::Length(Length::parse(raw?).ok()?),
        A::Align => Value::Token(match raw? {
            "start" | "left" => "left",
            "center" => "center",
            "end" | "right" => "right",
            "justify" => "justify",
            _ => return None,
        }),
        A::Vertical => Value::Token(match raw? {
            "top" => "top",
            "middle" => "middle",
            "bottom" => "bottom",
            _ => return None,
        }),
        A::Brightness | A::Contrast => Value::number(raw?.strip_suffix('%')?.parse().ok()?)?,
        A::Opacity => {
            let percent = raw?.strip_suffix('%')?.parse::<f64>().ok()?;
            if !(0.0..=100.0).contains(&percent) {
                return None;
            }
            Value::Number(percent / 100.0)
        },
        A::Padding => {
            let mut parts = Vec::new();
            for side in SIDES {
                let length = Length::parse(get(side).or(raw)?).ok()?;
                parts.push(format!("{}pt", DotNetDouble(length.points())));
            }
            if parts.iter().all(|part| part == &parts[0]) {
                parts.truncate(1)
            }
            Value::Text(Cow::Owned(parts.join(",")))
        },
        A::Shadow => match raw? {
            "hidden" => Value::Token("none"),
            "visible" => Value::Text(Cow::Owned(get(A::ShadowColor)?.to_ascii_uppercase())),
            _ => return None,
        },
        _ => return None,
    })
}

pub(super) fn stage(
    changes: &mut Format,
    original: &[(A, String)],
    key: A,
    name: &'static str,
    arg: &Arg,
) -> Result<()> {
    let bad = || {
        let message = match key {
            A::Font => "font needs a single family name without quotes",
            A::Color => "color needs an opaque RGB color",
            A::Size => "size needs a positive font size in points",
            A::Underline => "underline is single, double or none",
            A::Align => "align is left, center, right or justify",
            A::Vertical => "valign is top, middle or bottom",
            A::Padding => {
                "margin needs one length or four lengths in left, top, right, bottom order"
            },
            A::Shadow => "shadow supports an opaque RGB color, true, false or none",
            A::Brightness | A::Contrast => "the value must be a percentage from -100 to 100",
            A::Opacity => "opacity needs a fraction from 0 to 1 or a percentage from 0% to 100%",
            _ => "use true or false",
        };
        if matches!(key, A::Shadow | A::Font) {
            Error::new(Code::UnsupportedProperty, message)
                .with_format(litchi_core::FileFormat::Ods)
                .with_property_wire(name)
        } else {
            invalid(name, message)
        }
    };
    let text = arg.text().ok_or_else(bad)?;
    let token = text.to_ascii_lowercase();
    let first = changes.len();
    let mut put = |key, v: &str| changes.push((key, v.to_owned()));
    match key {
        A::Bold => put(key, if arg.flag() { "bold" } else { "normal" }),
        A::Italic => put(key, if arg.flag() { "italic" } else { "normal" }),
        A::Font if value(original, key).is_some_and(|v| v.as_str() == Some(text.as_str())) => {
            return Ok(());
        },
        A::Font
            if !text.trim().is_empty()
                && !text.contains(['\'', '"', ','])
                && !text.chars().any(char::is_control) =>
        {
            put(key, &text)
        },
        A::Color => {
            let Arg::Color(color) = arg else {
                return Err(bad());
            };
            if !matches!(color.base(), crate::value::Base::Rgb(v) if v.is_opaque()) {
                return Err(bad());
            }
            put(key, &rgb(name, color)?)
        },
        A::Size => {
            let Arg::Length(length) = arg else {
                return Err(bad());
            };
            put(key, &format!("{}pt", DotNetDouble(length.points())))
        },
        A::Underline => {
            let kind = match token.as_str() {
                "single" | "true" | "sng" => "single",
                "double" | "dbl" => "double",
                "none" | "false" | "" => "none",
                _ => return Err(bad()),
            };
            put(key, if kind == "none" { "none" } else { "solid" });
            put(A::UnderlineType, kind);
        },
        A::Align => put(
            key,
            match token.as_str() {
                "left" | "l" => "start",
                "center" | "centre" | "ctr" => "center",
                "right" | "r" => "end",
                "justify" | "just" => "justify",
                _ => return Err(bad()),
            },
        ),
        A::Vertical => put(
            key,
            match token.as_str() {
                "top" | "t" => "top",
                "middle" | "center" | "ctr" => "middle",
                "bottom" | "b" => "bottom",
                _ => return Err(bad()),
            },
        ),
        A::Padding => {
            let mut parts = text.split(',');
            for side in SIDES {
                let part = if text.contains(',') {
                    parts.next().ok_or_else(bad)?
                } else {
                    &text
                };
                let length =
                    Length::parse_in(part.trim(), LengthContext::LineWidth).map_err(|_| bad())?;
                put(side, &format!("{}pt", DotNetDouble(length.points())));
            }
            if text.contains(',') && parts.next().is_some() {
                return Err(bad());
            }
        },
        A::Shadow if matches!(token.as_str(), "none" | "false") => put(key, "hidden"),
        A::Shadow => {
            let color = Color::parse(
                if token == "true" { "000000" } else { &text },
                ColorContext::Drawing,
            )
            .map_err(|_| bad())?;
            if !matches!(color.base(), crate::value::Base::Rgb(v) if v.is_opaque()) {
                return Err(bad());
            }
            put(key, "visible");
            put(A::ShadowColor, &rgb(name, &color).map_err(|_| bad())?)
        },
        A::Brightness | A::Contrast => {
            let n: f64 = text
                .trim()
                .strip_suffix('%')
                .unwrap_or(text.trim())
                .parse()
                .map_err(|_| bad())?;
            if !(-100.0..=100.0).contains(&n) {
                return Err(bad());
            }
            put(key, &format!("{}%", DotNetDouble(n)));
        },
        A::Opacity => {
            let n = match text.trim().strip_suffix('%') {
                Some(p) => p.parse::<f64>().map_err(|_| bad())?,
                None => text.trim().parse::<f64>().map_err(|_| bad())? * 100.,
            };
            if !(0.0..=100.).contains(&n) {
                return Err(bad());
            }
            if let Some(Value::Number(current)) = value(original, key)
                && current == n / 100.0
            {
                return Ok(());
            }
            put(
                key,
                &format!("{}%", DotNetDouble((n * 1000.0).round() / 1000.0)),
            );
        },
        _ => return Err(bad()),
    }
    if !original.is_empty()
        && value(original, key).is_some_and(|old| Some(old) == value(changes, key))
    {
        changes.truncate(first);
    }
    Ok(())
}

pub(super) fn picture_size(file: &super::Ods, path: &str) -> Option<i64> {
    use super::OdsOwner;
    let path = path.strip_prefix("./").unwrap_or(path);
    let size = match file.owner() {
        OdsOwner::Eager { package, .. } => package.picture_size(path),
        #[cfg(any(unix, windows))]
        OdsOwner::Source { spreadsheet, .. } => spreadsheet.picture_size(path),
        OdsOwner::Flat(_) => return None,
    };
    i64::try_from(size.ok()??).ok()
}

/// Replay and explicit package references must satisfy the same image
/// limits as a local file, including for foreign package members.
pub(super) fn validate(
    image: &litchi_ods::document::Resource,
) -> Result<litchi_odf_common::media::authoring::Format> {
    let format = litchi_odf_common::media::authoring::Format::sniff(image.as_bytes())
        .filter(|format| {
            format.media_type().eq_ignore_ascii_case(image.media_type())
                || (format.media_type() == "image/jpeg"
                    && image.media_type().eq_ignore_ascii_case("image/jpg"))
        })
        .ok_or_else(|| invalid("src", "invalid embedded picture or media type"))?;
    crate::format::odf_picture::dimensions(image.as_bytes())?;
    Ok(format)
}
