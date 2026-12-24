//! Parse the values of DrawingML paragraph properties.

use super::{Result, Scalar, TextSetter, invalid_format, percent_input, scaled};
use litchi_drawingml::text::{AutoNumber, body::Spacing};
use litchi_pptx::opened::ListStyle;

pub(in crate::format::pptx::write) type Tab = (i32, litchi_drawingml::text::TabAlignment);

pub(super) fn tab_stops(value: Option<Scalar<'_>>) -> Result<Box<[Tab]>> {
    use litchi_drawingml::text::TabAlignment::{Center, Decimal, Left, Right};
    let stops = crate::format::presentation_values::tab_stops(value)
        .map_err(|e| e.with_format(litchi_core::FileFormat::Pptx))?;
    Ok(stops
        .into_iter()
        .map(|(emu, index)| (emu, [Left, Center, Right, Decimal][usize::from(index)]))
        .collect())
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
