//! Office 2007 conditional-format visual rules.

use litchi_xls::sheet_features as src;
use litchi_xlsx::{authoring::VisualRule, color::Rgb, conditional_formatting as cf};

fn color(source: src::FormatColor) -> Option<cf::Color> {
    let mut out = cf::Color {
        rgb: None,
        theme: None,
        indexed: None,
        automatic: None,
        tint: (source.tint != 0.0).then_some(source.tint),
    };
    if !(-1.0..=1.0).contains(&source.tint) {
        return None;
    }
    match source.kind {
        1 => out.indexed = Some(source.value),
        2 => {
            let [r, g, b, _] = source.value.to_le_bytes();
            out.rgb = Some(Rgb::new(r, g, b));
        },
        3 => out.theme = Some(source.value),
        _ => return None,
    }
    Some(out)
}

fn threshold(t: &src::Threshold) -> Option<cf::Value> {
    use cf::ValueKind::*;
    let kind = match t.kind {
        1 => Number,
        2 => Min,
        3 => Max,
        4 => Percent,
        5 => Percentile,
        7 => Formula,
        _ => return None,
    };
    if !matches!(kind, Min | Max) && t.value.is_none() {
        return None;
    }
    Some(cf::Value {
        kind,
        value: t.value.clone(),
        formula: None,
        greater_than_or_equal: true,
    })
}

pub(super) fn rule(source: &src::Rule, details: &src::VisualDetails) -> Option<VisualRule> {
    use cf::IconSet::*;
    const SETS: [cf::IconSet; 17] = [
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
    ];
    match source.rule_type {
        src::RuleType::DataBar => {
            let bar = source.data_bar.as_ref()?;
            Some(VisualRule::DataBar(cf::DataBar {
                thresholds: vec![threshold(&bar.min)?, threshold(&bar.max)?],
                colors: vec![cf::NamedColor {
                    role: cf::ColorRole::Color,
                    color: color(*details.colors.first()?)?,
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
            let scale = source.color_scale.as_ref()?;
            if !(2..=3).contains(&scale.points.len()) {
                return None;
            }
            Some(VisualRule::ColorScale(cf::ColorScale {
                thresholds: scale
                    .points
                    .iter()
                    .map(|(t, _)| threshold(t))
                    .collect::<Option<_>>()?,
                colors: details
                    .colors
                    .iter()
                    .copied()
                    .map(color)
                    .collect::<Option<_>>()?,
            }))
        },
        src::RuleType::IconSet => {
            let icons = source.icon_set.as_ref()?;
            let set = *SETS.get(usize::from(icons.icon_set))?;
            if usize::from(set.len()) != icons.thresholds.len() {
                return None;
            }
            let thresholds = icons
                .thresholds
                .iter()
                .zip(&details.inclusive)
                .map(|(t, inclusive)| {
                    let mut value = threshold(t)?;
                    value.greater_than_or_equal = *inclusive;
                    Some(value)
                })
                .collect::<Option<_>>()?;
            Some(VisualRule::IconSet(cf::Icons {
                set,
                thresholds,
                show_value: icons.show_value,
                percent: true,
                reverse: icons.reverse,
            }))
        },
        _ => None,
    }
}
