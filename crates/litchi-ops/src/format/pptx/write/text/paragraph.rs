//! Parse the values of DrawingML paragraph properties.

use super::{Code, Result, Scalar, TextSetter, error, invalid_format, percent_input, scaled};
use litchi_drawingml::text::{AutoNumber, body::Spacing};
use litchi_pptx::opened::ListStyle;

pub(in crate::format::pptx::write) type Tab = (i32, litchi_drawingml::text::TabAlignment);

pub(super) fn tab_stops(value: Option<Scalar<'_>>) -> Result<Box<[Tab]>> {
    use crate::value::Length;
    use litchi_drawingml::text::TabAlignment;
    let invalid = || {
        error(
            Code::InvalidValue,
            "expected up to 32 distinct tab stops such as 720:center,1in:r",
        )
    };
    let mut stops = Vec::new();
    let mut push = |s: &str| -> Result<()> {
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
            "start" | "left" | "l" => TabAlignment::Left,
            "center" | "ctr" => TabAlignment::Center,
            "right" | "end" | "r" => TabAlignment::Right,
            "decimal" | "dec" => TabAlignment::Decimal,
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
    Ok(stops.into_boxed_slice())
}

pub(super) fn line_spacing(value: &str, setter: TextSetter) -> Result<Spacing> {
    // Paragraphs also accept Word's physical units and uppercase suffixes.
    let paragraph = setter == TextSetter::ParagraphSpacing;
    if paragraph
        && let Some(unit) = value.get(value.len().saturating_sub(2)..)
        && ["in", "cm", "pt"]
            .iter()
            .any(|u| unit.eq_ignore_ascii_case(u))
    {
        let length = crate::value::Length::parse(value).map_err(|_| invalid_format())?;
        return Ok(Spacing::Points(
            scaled(length.points(), 100.0, 0, 158_400)? as u32
        ));
    }
    if let Some(points) = value.strip_suffix("pt") {
        return Ok(Spacing::Points(scaled(
            litchi_drawingml::lexical::number(points).map_err(|_| invalid_format())?,
            100.0,
            0,
            158_400,
        )? as u32));
    }
    let minimum = i32::from(paragraph);
    if value.ends_with('%') {
        return Ok(Spacing::Percent(
            percent_input(value, minimum, 13_200_000)? as u32
        ));
    }
    let amount = if paragraph {
        value.strip_suffix(['x', 'X'])
    } else {
        value.strip_suffix('x')
    }
    .unwrap_or(value);
    Ok(Spacing::Percent(scaled(
        litchi_drawingml::lexical::number(amount).map_err(|_| invalid_format())?,
        100_000.0,
        minimum,
        13_200_000,
    )? as u32))
}

pub(super) fn list_style(value: &str) -> Result<ListStyle> {
    Ok(match value {
        "none" => ListStyle::None,
        "bullet" => ListStyle::Character('•'),
        "dash" => ListStyle::Character('–'),
        "arrow" => ListStyle::Character('►'),
        "check" => ListStyle::Character('✓'),
        "star" => ListStyle::Character('★'),
        "numbered" => ListStyle::Numbered(AutoNumber::ArabicPeriod),
        "alpha" | "alphaLc" => ListStyle::Numbered(AutoNumber::AlphaLowerPeriod),
        "alphaUc" => ListStyle::Numbered(AutoNumber::AlphaUpperPeriod),
        "roman" | "romanLc" => ListStyle::Numbered(AutoNumber::RomanLowerPeriod),
        "romanUc" => ListStyle::Numbered(AutoNumber::RomanUpperPeriod),
        other => match other.parse::<AutoNumber>() {
            Ok(scheme) => ListStyle::Numbered(scheme),
            Err(_) => {
                let mut chars = other.chars();
                let first = chars.next().ok_or_else(invalid_format)?;
                if chars.next().is_some() {
                    return Err(invalid_format());
                }
                ListStyle::Character(first)
            },
        },
    })
}
