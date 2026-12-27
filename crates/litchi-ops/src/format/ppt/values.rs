//! Display and query values shared by the binary and XML presentation adapters.

#[cfg(any(feature = "ppt", feature = "pptx"))]
use crate::value::Tokens;

#[cfg(any(feature = "ppt", feature = "pptx"))]
/// Run underline styles: OfficeCLI prints `single` and `double` for `sng`
/// and `dbl`, and every other `ST_TextUnderlineType` token as written.
pub(crate) static UNDERLINE: Tokens = Tokens::new(
    "underline",
    &[
        "single",
        "double",
        "words",
        "heavy",
        "dotted",
        "dottedHeavy",
        "dash",
        "dashHeavy",
        "dashLong",
        "dashLongHeavy",
        "dotDash",
        "dotDashHeavy",
        "dotDotDash",
        "dotDotDashHeavy",
        "wavy",
        "wavyHeavy",
        "wavyDbl",
        "none",
    ],
    // OfficeCLI also takes `true` for single and `false` for none.
    &[("dbl", 1), ("false", 17), ("sng", 0), ("true", 0)],
);

/// Paragraph alignment, as OfficeCLI's `MapTextAlignToFriendly` prints it.
#[cfg(any(feature = "ppt", feature = "pptx"))]
pub(crate) static ALIGN: Tokens = Tokens::new(
    "alignment",
    &[
        "left", "center", "right", "justify", "justLow", "dist", "thaiDist",
    ],
    &[
        ("ctr", 1),
        ("distributed", 5),
        ("just", 3),
        ("l", 0),
        ("r", 2),
    ],
);

/// `value` with at most `places` decimals and no trailing zeros, as .NET's
/// `0.##` format writes it.
pub(crate) fn decimal(value: f64, places: usize) -> String {
    let mut text = format!("{value:.places$}");
    if text.contains('.') {
        while text.ends_with('0') {
            text.pop();
        }
        if text.ends_with('.') {
            text.pop();
        }
    }
    if text == "-0" {
        text.remove(0);
    }
    text
}

/// The channels of an RGB color that also supplies an alpha: eight digits
/// (`#RRGGBBAA` or `AARRGGBB`) or another spelling that is not opaque.
pub(crate) fn color_with_alpha(text: &str) -> Option<([u8; 3], u8)> {
    use crate::value::{Base, Color, ColorContext};
    let text = text.trim();
    let color = Color::parse(text, ColorContext::Drawing).ok()?;
    let Base::Rgb(rgb) = color.base() else {
        return None;
    };
    let hex = text.strip_prefix('#').unwrap_or(text);
    let digits = hex.len() == 8 && hex.bytes().all(|b| b.is_ascii_hexdigit());
    ((digits || rgb.alpha() != 255)
        && color.transforms().is_empty()
        && !text.eq_ignore_ascii_case("transparent"))
    .then(|| ([rgb.red(), rgb.green(), rgb.blue()], rgb.alpha()))
}

/// An alpha in the color owns the opacity. Warning mode can then drop
/// the redundant property and keep the complete color in either key order.
#[cfg(any(feature = "ppt", feature = "pptx"))]
pub(crate) fn check_background_alpha(props: &crate::Props<'_>) -> crate::Result<()> {
    use crate::value::{Scalar, ValueType};
    use crate::{Code, Error};
    let mut color = None;
    for (key, value) in props.iter() {
        if key.eq_ignore_ascii_case("background") && color.replace(value).is_some() {
            return Err(Error::new(
                Code::InvalidArgument,
                "a background property was assigned twice",
            )
            .with_property_wire(key.as_str()));
        }
    }
    let Some(color) = color else {
        return Ok(());
    };
    let rgba = color.with_coerced(ValueType::Text, |v| {
        let Some(Scalar::Text(text)) = v else {
            return Ok(false);
        };
        Ok(color_with_alpha(text).is_some())
    });
    if !matches!(rgba, Ok(true)) {
        return Ok(());
    }
    let mut last = None;
    for (key, alpha) in props.iter() {
        if !key.eq_ignore_ascii_case("background.alpha") {
            continue;
        }
        alpha
            .with_coerced(ValueType::Int, |value| match value {
                Some(Scalar::Int(0..=100)) => Ok(()),
                _ => Err(Error::new(
                    Code::InvalidValue,
                    "expected a background opacity from 0 to 100",
                )),
            })
            .map_err(|e| e.with_property_wire(key.as_str()))?;
        last = Some(key);
    }
    last.map_or(Ok(()), |key| {
        Err(Error::new(
            Code::UnsupportedProperty,
            "the background color already supplies an alpha channel",
        )
        .with_property_wire(key.as_str()))
    })
}

/// Presentation tab stops use twips for bare numbers. Alignment follows
/// the [MS-PPT] TextTabTypeEnum order (left, center, right, decimal).
#[cfg(any(feature = "ppt", feature = "pptx"))]
pub(crate) fn tab_stops(value: Option<crate::value::Scalar<'_>>) -> crate::Result<Vec<(i32, u16)>> {
    use crate::value::Length;
    use crate::value::Scalar;
    let invalid = || {
        crate::Error::new(
            crate::Code::InvalidValue,
            "expected up to 32 distinct tab stops such as 720:center,1in:r",
        )
    };
    let mut stops = Vec::new();
    let mut push = |s: &str| -> crate::Result<()> {
        if stops.len() == 32 {
            return Err(invalid());
        }
        let (pos, align) = s.trim().split_once(':').unwrap_or((s.trim(), "start"));
        let length = match pos.parse::<i32>() {
            Ok(twips @ -31_680..=31_680) => Length::from_twips(twips),
            Ok(_) => return Err(invalid()),
            Err(_) => Length::parse(pos).map_err(|_| invalid())?,
        };
        let align = match align {
            "start" | "left" | "l" => 0,
            "center" | "ctr" => 1,
            "right" | "end" | "r" => 2,
            "decimal" | "dec" => 3,
            _ => return Err(invalid()),
        };
        stops.push((i32::try_from(length.emu()).map_err(|_| invalid())?, align));
        Ok(())
    };
    match value {
        None => {},
        Some(Scalar::Text(text)) => text.split(',').try_for_each(push)?,
        Some(Scalar::List(items)) => items.iter().try_for_each(|s| push(s))?,
        _ => return Err(invalid()),
    }
    stops.sort_unstable_by_key(|t| t.0);
    if stops.windows(2).any(|w| w[0].0 == w[1].0) {
        return Err(invalid());
    }
    Ok(stops)
}
