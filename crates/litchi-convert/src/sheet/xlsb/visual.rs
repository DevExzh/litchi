//! Color scales, data bars and icon sets between BIFF12 and SpreadsheetML.

use crate::sheet::model::Range;
use litchi_xlsb::conditional_formatting as bin;
use litchi_xlsx::{authoring::VisualRule, color::Rgb, conditional_formatting as xml};

/// `CFVOtype` codes of the threshold kinds both formats have.
const KINDS: [(xml::ValueKind, u8); 6] = [
    (xml::ValueKind::Number, 1),
    (xml::ValueKind::Min, 2),
    (xml::ValueKind::Max, 3),
    (xml::ValueKind::Percent, 4),
    (xml::ValueKind::Percentile, 5),
    (xml::ValueKind::Formula, 7),
];

fn threshold_to_binary(value: &xml::Value) -> Option<bin::Value> {
    let (_, code) = *KINDS.iter().find(|(kind, _)| *kind == value.kind)?;
    let text = match code {
        2 | 3 => None,
        7 => return None,
        _ => {
            let text = value.value.as_ref()?;
            text.parse::<f64>().ok().filter(|n| n.is_finite())?;
            Some(text.clone())
        },
    };
    let mut out = bin::Value::new(code, text);
    out.greater_than_or_equal = value.greater_than_or_equal;
    Some(out)
}

fn thresholds_to_binary(values: &[xml::Value]) -> Option<Vec<bin::Value>> {
    let mut out = Vec::with_capacity(values.len());
    for value in values {
        out.push(threshold_to_binary(value)?);
    }
    Some(out)
}

fn threshold_to_xml(value: &bin::Value, inclusive: bool) -> Option<xml::Value> {
    let (kind, code) = *KINDS.iter().find(|(_, code)| *code == value.cfvo_type)?;
    if code == 7
        && litchi_sheet::formula::rule::text_refusal(
            litchi_core::FileFormat::Xlsx,
            value.value.as_deref()?,
        )
        .is_some()
    {
        return None;
    }
    if !matches!(code, 2 | 3) && value.value.is_none() {
        return None;
    }
    Some(xml::Value {
        kind,
        value: value.value.clone().filter(|_| !matches!(code, 2 | 3)),
        formula: None,
        greater_than_or_equal: inclusive,
    })
}

fn color_to_binary(color: &xml::Color) -> Option<u32> {
    let rgb = color.rgb.filter(|_| color.tint.is_none())?;
    Some(u32::from_be_bytes([
        0xFF,
        rgb.red(),
        rgb.green(),
        rgb.blue(),
    ]))
}

fn color_to_xml(color: &bin::Color) -> xml::Color {
    let index = || Some(u32::from(color.index));
    xml::Color {
        rgb: color.argb.map(|argb| {
            let [_, red, green, blue] = argb.to_be_bytes();
            Rgb::new(red, green, blue)
        }),
        theme: (color.color_type == 3).then(index).flatten(),
        indexed: (color.color_type == 1).then(index).flatten(),
        automatic: (color.color_type == 0).then_some(true),
        tint: (color.tint != 0).then(|| (f64::from(color.tint) / 32_767.0).max(-1.0)),
    }
}

/// The BIFF12 collection of one visual rule; its priority is 1.
pub(in crate::sheet) fn to_binary(
    source: &VisualRule,
    ranges: &[Range],
    stop: bool,
) -> Option<bin::Formatting> {
    let mut rule;
    match source {
        VisualRule::IconSet(icons) => {
            let thresholds = thresholds_to_binary(&icons.thresholds)?;
            if thresholds.iter().any(|value| value.value.is_none()) {
                return None;
            }
            // The core icon sets have the same order in both formats.
            let mut set = bin::IconSet::new(icons.set as u8, thresholds);
            set.reverse = icons.reverse;
            set.show_value = icons.show_value;
            rule = bin::Rule::new(bin::RuleType::IconSet, 1);
            rule.icon_set = Some(set);
        },
        VisualRule::ColorScale(scale) => {
            let mut points = thresholds_to_binary(&scale.thresholds)?.into_iter();
            let mut colors = scale.colors.iter();
            let mut next = || Some((points.next()?, color_to_binary(colors.next()?)?));
            let low = next()?;
            let mut high = next()?;
            let mut middle = None;
            if scale.thresholds.len() > 2 {
                middle = Some(std::mem::replace(&mut high, next()?));
            }
            if points.next().is_some() {
                return None;
            }
            let mut scale = bin::Scale::new(low.0, high.0, low.1, high.1);
            if let Some((value, color)) = middle {
                scale = scale.with_middle(value, color);
            }
            rule = bin::Rule::new(bin::RuleType::ColorScale, 1);
            rule.color_scale = Some(scale);
        },
        VisualRule::DataBar(bar) => {
            let [low, high] = bar.thresholds.as_slice() else {
                return None;
            };
            let (low, high) = (threshold_to_binary(low)?, threshold_to_binary(high)?);
            let fill = bar
                .colors
                .iter()
                .find(|color| color.role == xml::ColorRole::Color)?;
            let mut out = bin::Bar::new(low, high, color_to_binary(&fill.color)?);
            out.show_value = bar.show_value;
            out.min_length = u8::try_from(bar.min_length).ok()?;
            out.max_length = u8::try_from(bar.max_length).ok()?;
            rule = bin::Rule::new(bin::RuleType::DataBar, 1);
            rule.data_bar = Some(out);
        },
        _ => return None,
    }
    rule.stop_if_true = stop;
    let mut group = bin::Formatting::new(ranges.iter().map(Range::text).collect());
    group.add_rule(rule);
    super::rules::writable(&group).then_some(group)
}

/// The SpreadsheetML form of a visual BIFF12 rule.
pub(super) fn to_xml(rule: &bin::Rule) -> Option<VisualRule> {
    let value = |value| threshold_to_xml(value, true);
    match rule.rule_type {
        bin::RuleType::ColorScale => {
            let scale = rule.color_scale.as_ref()?;
            let mut thresholds = vec![value(&scale.min_cfvo)?];
            let mut colors = vec![color_to_xml(&scale.min_color_record)];
            if let (Some(point), Some(color)) = (&scale.mid_cfvo, &scale.mid_color_record) {
                thresholds.push(value(point)?);
                colors.push(color_to_xml(color));
            }
            thresholds.push(value(&scale.max_cfvo)?);
            colors.push(color_to_xml(&scale.max_color_record));
            Some(VisualRule::ColorScale(xml::ColorScale {
                thresholds,
                colors,
            }))
        },
        bin::RuleType::DataBar => {
            let bar = rule.data_bar.as_ref()?;
            Some(VisualRule::DataBar(xml::DataBar {
                thresholds: vec![value(&bar.min_cfvo)?, value(&bar.max_cfvo)?],
                colors: vec![xml::NamedColor {
                    role: xml::ColorRole::Color,
                    color: color_to_xml(&bar.color_record),
                }],
                min_length: bar.min_length.into(),
                max_length: bar.max_length.into(),
                show_value: bar.show_value,
                border: false,
                gradient: true,
                axis_position: xml::Axis::None,
                direction: xml::Direction::LeftToRight,
            }))
        },
        bin::RuleType::IconSet => {
            let icons = rule.icon_set.as_ref()?;
            let set =
                *crate::sheet::xls::visual::ICON_SETS.get(usize::from(icons.icon_set_type))?;
            if usize::from(set.len()) != icons.cfvos.len() {
                return None;
            }
            let mut thresholds = Vec::with_capacity(icons.cfvos.len());
            for point in &icons.cfvos {
                thresholds.push(threshold_to_xml(point, point.greater_than_or_equal)?);
            }
            Some(VisualRule::IconSet(xml::Icons {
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
