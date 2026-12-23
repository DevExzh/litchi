//! Display and query values shared by the binary and XML presentation adapters.

use crate::value::Tokens;

/// Paragraph alignment, as OfficeCLI's `MapTextAlignToFriendly` prints it.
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

/// A trailing alpha byte owns the opacity. Warning mode can then drop
/// the redundant property and keep the complete color in either key order.
pub(crate) fn check_background_alpha(props: &crate::Props<'_>) -> crate::Result<()> {
    use crate::value::{Scalar, ValueType};
    use crate::{Code, Error};
    let mut color = None;
    let mut opacity = None;
    for (key, value) in props.iter() {
        let slot = if key.eq_ignore_ascii_case("background.alpha") {
            &mut opacity
        } else if key.eq_ignore_ascii_case("background") {
            &mut color
        } else {
            continue;
        };
        if slot.replace((key, value)).is_some() {
            return Err(Error::new(
                Code::InvalidArgument,
                "a background property was assigned twice",
            )
            .with_property_wire(key.as_str()));
        }
    }
    let (Some((_, color)), Some((key, alpha))) = (color, opacity) else {
        return Ok(());
    };
    let rgba = color.with_coerced(ValueType::Text, |v| {
        let Some(Scalar::Text(text)) = v else {
            return Ok(false);
        };
        let hex = text.trim().trim_start_matches('#');
        Ok(hex.len() == 8 && hex.bytes().all(|b| b.is_ascii_hexdigit()))
    });
    if !matches!(rgba, Ok(true)) {
        return Ok(());
    }
    alpha
        .with_coerced(ValueType::Int, |value| {
            Err(if matches!(value, Some(Scalar::Int(0..=100))) {
                Error::new(
                    Code::UnsupportedProperty,
                    "the background color already supplies an alpha channel",
                )
            } else {
                Error::new(
                    Code::InvalidValue,
                    "expected a background opacity from 0 to 100",
                )
            })
        })
        .map_err(|e| e.with_property_wire(key.as_str()))
}

/// Presentation tab stops use twips for bare numbers. Alignment follows
/// the [MS-PPT] TextTabTypeEnum order (left, center, right, decimal).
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
