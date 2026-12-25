//! Color scales, data bars and icon sets between BIFF12 and SpreadsheetML.

use crate::sheet::model::Range;
use litchi_xlsb::{conditional_formatting as bin, raw::Limits};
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

fn threshold_to_xml(value: &bin::Value, inclusive: bool) -> Option<xml::Value> {
    let (kind, code) = *KINDS.iter().find(|(_, code)| *code == value.cfvo_type)?;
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
    let values = |source: &[xml::Value]| {
        source
            .iter()
            .map(threshold_to_binary)
            .collect::<Option<Vec<_>>>()
    };
    let mut rule;
    match source {
        VisualRule::IconSet(icons) => {
            let thresholds = values(&icons.thresholds)?;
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
            let mut colors = scale.colors.iter().map(color_to_binary);
            let mut points = values(&scale.thresholds)?
                .into_iter()
                .map(|value| Some((value, colors.next()??)))
                .collect::<Option<Vec<_>>>()?;
            let middle = (points.len() == 3).then(|| points.remove(1));
            let [low, high] = <[_; 2]>::try_from(points).ok()?;
            let mut scale = bin::Scale::new(low.0, high.0, low.1, high.1);
            if let Some((value, color)) = middle {
                scale = scale.with_middle(value, color);
            }
            rule = bin::Rule::new(bin::RuleType::ColorScale, 1);
            rule.color_scale = Some(scale);
        },
        VisualRule::DataBar(bar) => {
            let [low, high] = <[_; 2]>::try_from(values(&bar.thresholds)?).ok()?;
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
    let mut sink = litchi_xlsb::raw::Encoder::new(std::io::sink(), Limits::DEFAULT);
    bin::write_conditional_formattings(&mut sink, std::slice::from_ref(&group)).ok()?;
    Some(group)
}

/// The SpreadsheetML form of a visual BIFF12 rule.
pub(super) fn to_xml(rule: &bin::Rule) -> Option<VisualRule> {
    let value = |value| threshold_to_xml(value, true);
    match rule.rule_type {
        bin::RuleType::ColorScale => {
            let scale = rule.color_scale.as_ref()?;
            let points = [
                Some((&scale.min_cfvo, &scale.min_color_record)),
                scale.mid_cfvo.as_ref().zip(scale.mid_color_record.as_ref()),
                Some((&scale.max_cfvo, &scale.max_color_record)),
            ];
            let points = points.iter().flatten();
            Some(VisualRule::ColorScale(xml::ColorScale {
                thresholds: points
                    .clone()
                    .map(|(point, _)| value(point))
                    .collect::<Option<_>>()?,
                colors: points.map(|(_, color)| color_to_xml(color)).collect(),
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
            let set = *crate::sheet::xls::visual::SETS.get(usize::from(icons.icon_set_type))?;
            if usize::from(set.len()) != icons.cfvos.len() {
                return None;
            }
            Some(VisualRule::IconSet(xml::Icons {
                set,
                thresholds: icons
                    .cfvos
                    .iter()
                    .map(|point| threshold_to_xml(point, point.greater_than_or_equal))
                    .collect::<Option<_>>()?,
                show_value: icons.show_value,
                percent: true,
                reverse: icons.reverse,
            }))
        },
        _ => None,
    }
}
