//! Office 2007 conditional-format visual rules.

use crate::Reason;
use litchi_xls::sheet_features as src;
use litchi_xlsx::{authoring::VisualRule, color::Rgb, conditional_formatting as cf};

fn color(source: src::FormatColor) -> Result<cf::Color, Reason> {
    let mut out = cf::Color {
        rgb: None,
        theme: None,
        indexed: None,
        automatic: None,
        tint: (source.tint != 0.0).then_some(source.tint),
    };
    if !(-1.0..=1.0).contains(&source.tint) {
        return Err(Reason::UnreadableSource);
    }
    match source.kind {
        0 => out.automatic = Some(true),
        1 => out.indexed = Some(source.value),
        2 => {
            let [r, g, b, _] = source.value.to_le_bytes();
            out.rgb = Some(Rgb::new(r, g, b));
        },
        3 => out.theme = Some(source.value),
        4 => return Err(Reason::NotRepresentable),
        _ => return Err(Reason::NotYetSupported),
    }
    Ok(out)
}

fn threshold(t: &src::Threshold) -> Result<cf::Value, Reason> {
    use cf::ValueKind::*;
    let kind = match t.kind {
        1 => Number,
        2 => Min,
        3 => Max,
        4 => Percent,
        5 => Percentile,
        7 => Formula,
        _ => return Err(Reason::NotYetSupported),
    };
    if !matches!(kind, Min | Max) && t.value.is_none() {
        return Err(if t.kind == 7 {
            Reason::FormulaNotTranslatable
        } else {
            Reason::UnreadableSource
        });
    }
    Ok(cf::Value {
        kind,
        value: t.value.clone(),
        formula: None,
        greater_than_or_equal: true,
    })
}

/// The core icon sets in the order of their BIFF codes.
pub(in crate::sheet) const SETS: [cf::IconSet; 17] = {
    use cf::IconSet::*;
    [
        ThreeArrows,
        ThreeArrowsGray,
        ThreeFlags,
        ThreeTrafficLights1,
        ThreeTrafficLights2,
        ThreeSigns,
        ThreeSymbols,
        ThreeSymbols2,
        FourArrows,
        FourArrowsGray,
        FourRedToBlack,
        FourRating,
        FourTrafficLights,
        FiveArrows,
        FiveArrowsGray,
        FiveRating,
        FiveQuarters,
    ]
};

pub(super) fn rule(source: &src::Rule, details: &src::VisualDetails) -> Result<VisualRule, Reason> {
    match source.rule_type {
        src::RuleType::DataBar => {
            let bar = source.data_bar.as_ref().ok_or(Reason::UnreadableSource)?;
            Ok(VisualRule::DataBar(cf::DataBar {
                thresholds: vec![threshold(&bar.min)?, threshold(&bar.max)?],
                colors: vec![cf::NamedColor {
                    role: cf::ColorRole::Color,
                    color: color(*details.colors.first().ok_or(Reason::UnreadableSource)?)?,
                }],
                min_length: bar.min_length.into(),
                max_length: bar.max_length.into(),
                show_value: bar.show_value,
                border: false,
                gradient: true,
                axis_position: cf::Axis::None,
                direction: if details.right_to_left {
                    cf::Direction::RightToLeft
                } else {
                    cf::Direction::LeftToRight
                },
            }))
        },
        src::RuleType::ColorScale => {
            let scale = source
                .color_scale
                .as_ref()
                .ok_or(Reason::UnreadableSource)?;
            if !(2..=3).contains(&scale.points.len()) {
                return Err(Reason::UnreadableSource);
            }
            Ok(VisualRule::ColorScale(cf::ColorScale {
                thresholds: scale
                    .points
                    .iter()
                    .map(|(t, _)| threshold(t))
                    .collect::<Result<_, Reason>>()?,
                colors: details
                    .colors
                    .iter()
                    .copied()
                    .map(color)
                    .collect::<Result<_, Reason>>()?,
            }))
        },
        src::RuleType::IconSet => {
            let icons = source.icon_set.as_ref().ok_or(Reason::UnreadableSource)?;
            let set = *SETS
                .get(usize::from(icons.icon_set))
                .ok_or(Reason::NotYetSupported)?;
            if usize::from(set.len()) != icons.thresholds.len() {
                return Err(Reason::UnreadableSource);
            }
            let thresholds = icons
                .thresholds
                .iter()
                .zip(&details.inclusive)
                .map(|(t, inclusive)| {
                    let mut value = threshold(t)?;
                    value.greater_than_or_equal = *inclusive;
                    Ok(value)
                })
                .collect::<Result<_, Reason>>()?;
            Ok(VisualRule::IconSet(cf::Icons {
                set,
                thresholds,
                show_value: icons.show_value,
                percent: true,
                reverse: icons.reverse,
            }))
        },
        _ => Err(Reason::NotYetSupported),
    }
}
