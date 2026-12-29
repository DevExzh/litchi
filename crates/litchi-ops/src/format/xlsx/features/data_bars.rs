//! Conditional formats replay in priority order. Each rule of a shared
//! range gets its own command, including its own differential style.
use super::{
    CF_KEYS, CF_PROPS, CfData, CfKey, DifferentialStyle, Item, Node, SheetHandle, Value, cf_value,
    differential_formats,
};
use crate::{Key, PropValue, Props, Result};
use litchi_xlsx::conditional_formatting::{
    Association, Axis, ColorRole, DifferentialRef, Kind, NamedColor, Payload, Source, ValueKind,
};
use std::collections::HashMap;

type Rules = Vec<(i32, Props<'static>)>;

impl Node<'_> {
    pub(crate) fn dump_rules(&self, other: bool, core: bool) -> Result<(Rules, bool, bool)> {
        let Item::Sheet(sheet) = self.item() else {
            return Ok(Default::default());
        };
        if !sheet.handle.is_grid() {
            return Ok(Default::default());
        }
        use litchi_xlsx::workbook::worksheet::DataBarMarkup;
        let markup = match &sheet.handle {
            SheetHandle::Eager { sheet, .. } => sheet.data_bar_markup()?,
            SheetHandle::Source { sheet } => sheet.data_bar_markup()?,
        };
        let same_color = match markup {
            DataBarMarkup::Absent if !other || core => return Ok(Default::default()),
            DataBarMarkup::Other if core => return Ok(Default::default()),
            DataBarMarkup::Candidate { same_color } => same_color,
            _ => Vec::new(),
        };
        let mut formats = sheet.handle.conditional_formats()?;
        let mut extensions = HashMap::new();
        let mut skip = false;
        let mut skip_bars = false;
        for f in &mut formats {
            for rule in &mut f.rules {
                if rule.source == Source::Core {
                    continue;
                }
                if let Association::EnhancesCore { priority } = rule.extension_association
                    && let Some(Payload::DataBar(bar)) = rule.payload.take()
                {
                    if rule
                        .extension_id
                        .as_ref()
                        .is_some_and(|id| same_color.contains(id))
                    {
                        skip_bars = true;
                    } else {
                        extensions.insert(priority, (f.ranges.clone(), bar));
                    }
                } else {
                    skip = true
                }
            }
        }
        let mut rules = Vec::new();
        let mut dxfs = None;
        for mut formatting in formats {
            let group = std::mem::take(&mut formatting.rules);
            let mut cf = CfData {
                formatting,
                dxf: None,
                bar: None,
            };
            for (ordinal, rule) in group.into_iter().enumerate() {
                if rule.source != Source::Core {
                    continue;
                }
                let priority = rule.priority.unwrap_or(0);
                let bar = rule.rule_type == Some(Kind::DataBar);
                let linked = bar && rule.extension_id.is_some();
                // The scalar reader addresses only the first rule of a
                // group and only writes a bar with a linked extension.
                if core && (ordinal != 0 || !linked) {
                    continue;
                }
                let style = match &rule.differential_format {
                    Some(DifferentialRef::StylesIndex(n)) => {
                        let styles = dxfs.get_or_insert_with(|| {
                            differential_formats(self.file()).unwrap_or_else(|_| {
                                skip = true;
                                Vec::new()
                            })
                        });
                        let Some(style) = styles.get(*n as usize) else {
                            skip = true;
                            continue;
                        };
                        skip |= style.border.is_some()
                            || style.alignment.is_some()
                            || style.number_format.is_some()
                            || style.protection.is_some()
                            || !style.extensions.is_empty();
                        let dxf = DifferentialStyle::project(style).ok();
                        skip |= dxf
                            .as_ref()
                            .is_none_or(|(style, complete)| !complete || style.is_empty());
                        dxf.map(|(style, _)| style)
                    },
                    Some(_) => {
                        skip = true;
                        continue;
                    },
                    None => None,
                };
                cf.dxf = style;
                cf.bar = extensions
                    .remove(&priority)
                    .filter(|(r, _)| r == &cf.formatting.ranges)
                    .map(|(_, v)| v);
                cf.formatting.rules.clear();
                cf.formatting.rules.push(rule);
                let props = if linked {
                    replay(&cf)
                } else {
                    classic(&cf, &mut skip)
                };
                if let Some(props) = props {
                    rules.push((priority, props));
                } else if bar {
                    skip_bars = true
                } else {
                    skip = true
                }
            }
        }
        rules.sort_by_key(|(priority, _)| *priority);
        Ok((rules, skip_bars, skip))
    }
}

fn classic(cf: &CfData, skip: &mut bool) -> Option<Props<'static>> {
    let rule = cf.formatting.rules.first()?;
    if cf.formatting.pivot || rule.extension_id.is_some() {
        return None;
    }
    if let Some(Payload::ColorScale(s)) = &rule.payload
        && s.colors.iter().any(|c| c.rgb.is_none() || c.tint.is_some())
    {
        return None;
    }
    if let Some(Payload::DataBar(b)) = &rule.payload
        && b.colors
            .first()
            .is_none_or(|c| c.color.rgb.is_none() || c.color.tint.is_some())
    {
        return None;
    }
    if let Some(style) = &cf.dxf
        && (style.size.is_some_and(|n| !(1.0..=409.0).contains(&n))
            || style
                .name
                .as_ref()
                .is_some_and(|v| v.is_empty() || v.chars().count() > 31))
    {
        return None;
    }
    let mut props = Props::new();
    for (&key, field) in CF_KEYS.iter().zip(CF_PROPS) {
        if matches!(key, CfKey::Priority | CfKey::DxfId)
            || (key == CfKey::Operator && rule.rule_type != Some(Kind::CellIs))
        {
            continue;
        }
        let Some(value) = cf_value(cf, key, super::Thresholds::All) else {
            continue;
        };
        let value = match value {
            Value::Int(i) => PropValue::Int(i),
            Value::Bool(b) => PropValue::Bool(b),
            _ if matches!(key, CfKey::Midpoint | CfKey::Min | CfKey::Max) => {
                let threshold = match rule.payload.as_ref()? {
                    Payload::ColorScale(s) => s.thresholds.get(1)?,
                    Payload::DataBar(b) => b.thresholds.get(usize::from(key == CfKey::Max))?,
                    _ => return None,
                };
                PropValue::from(format!("{}:{value}", threshold.kind.as_str()))
            },
            _ => PropValue::from(value.to_string()),
        };
        props.push(Key::wire(field.name), value);
    }
    let (projected, style) = super::super::feature_write::rules::classic(&props, 1, 0)?;
    let new = &projected.rules[0];
    *skip |= new.payload != rule.payload
        || new.formulas != rule.formulas
        || cf.dxf.as_ref().is_some_and(|d| d != &style);
    Some(props)
}

/// The properties a replay needs besides the two thresholds.
static KEYS: [(&str, CfKey); 10] = [
    ("ref", CfKey::Ref),
    ("color", CfKey::Color),
    ("minLength", CfKey::MinLength),
    ("maxLength", CfKey::MaxLength),
    ("showValue", CfKey::ShowValue),
    ("stopIfTrue", CfKey::StopIfTrue),
    ("direction", CfKey::Direction),
    ("axisPosition", CfKey::AxisPosition),
    ("negativeColor", CfKey::NegativeColor),
    ("axisColor", CfKey::AxisColor),
];

fn replay(cf: &CfData) -> Option<Props<'static>> {
    let rule = cf.formatting.rules.first()?;
    let Payload::DataBar(base) = rule.payload.as_ref()? else {
        return None;
    };
    let ext = cf.bar.as_ref()?;
    let hidden = ext.axis_position == Axis::None;
    let plain = |colors: &[NamedColor], role| {
        colors.iter().find(|c| c.role == role).is_some_and(|c| {
            c.color.rgb.is_some_and(|rgb| rgb.alpha() == 255) && c.color.tint.is_none()
        })
    };
    if cf.formatting.pivot
        || rule.differential_format.is_some()
        || ext.border
        || !ext.gradient
        || base.show_value != ext.show_value
        || !plain(&base.colors, ColorRole::Color)
        || !plain(&ext.colors, ColorRole::NegativeFill)
        || !(hidden || plain(&ext.colors, ColorRole::Axis))
    {
        return None;
    }
    let mut props = Props::new();
    for (i, key) in ["min", "max"].into_iter().enumerate() {
        let v = base.thresholds.get(i)?;
        let other = ext.thresholds.get(i)?;
        if v.kind != other.kind
            || !v.greater_than_or_equal
            || !other.greater_than_or_equal
            || v.value != other.formula
        {
            return None;
        }
        if let Some(value) = &v.value {
            if !matches!(
                v.kind,
                ValueKind::Number | ValueKind::Percent | ValueKind::Percentile | ValueKind::Formula
            ) || value.trim() != value
                || value.len() > 1024
                || super::super::write::dump::external(value)
                || (v.kind == ValueKind::Formula
                    && litchi_sheet::formula::rule::text_refusal(
                        litchi_core::FileFormat::Xlsx,
                        value,
                    )
                    .is_some())
            {
                return None;
            }
            props.push(Key::wire(key), format!("{}:{value}", v.kind.as_str()));
        } else if v.kind != [ValueKind::Min, ValueKind::Max][i] {
            return None;
        }
    }
    for (name, key) in &KEYS {
        if hidden && *key == CfKey::AxisColor {
            continue;
        }
        let value = match cf_value(cf, *key, super::Thresholds::All) {
            None => continue,
            Some(Value::Bool(on)) => PropValue::Bool(on),
            Some(Value::Int(n)) => PropValue::Int(n),
            Some(value) => PropValue::Text(value.to_string().into()),
        };
        props.push(Key::wire(*name), value);
    }
    Some(props)
}

#[cfg(test)]
#[test]
fn scalar_projection_only_collects_the_linked_bar() {
    use crate::{NewNode, create};
    let file = create(litchi_core::FileFormat::Xlsx)
        .unwrap()
        .add(
            "/Sheet1",
            NewNode::wire("cf")
                .prop(Key::wire("ref"), "A1")
                .prop(Key::wire("type"), "formula")
                .prop(Key::wire("formula"), "A1>0"),
        )
        .unwrap()
        .file
        .add(
            "/Sheet1",
            NewNode::wire("dataBar")
                .prop(Key::wire("ref"), "B1:B5")
                .prop(Key::wire("axisPosition"), "middle")
                .prop(Key::wire("negativeColor"), "#FF0000"),
        )
        .unwrap()
        .file;
    let sheet = file.get("/Sheet1").unwrap();
    let node = sheet.as_xlsx().unwrap();
    assert_eq!(node.dump_rules(true, false).unwrap().0.len(), 2);
    let scalar = node.dump_rules(true, true).unwrap().0;
    assert_eq!(scalar.len(), 1);
    assert!(scalar[0].1.get(Key::wire("axisPosition")).is_some());
}
