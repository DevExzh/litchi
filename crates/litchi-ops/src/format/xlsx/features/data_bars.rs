//! Project a linked data bar once, from its classic rule. The extension
//! rule has no independently replayable priority.
use std::collections::BTreeMap;

use super::{CfData, Data, Item, Kind, Node, SheetHandle, list, ranges};
use crate::{Key, Props, Result};
use litchi_xlsx::conditional_formatting::{
    Association, Color, ColorRole, Payload, Source, ValueKind,
};

impl Node<'_> {
    /// The bars of a sheet in the order of their priorities, so that a
    /// replay, which numbers them as it adds them, lets the same bar win.
    pub(crate) fn dump_data_bars(&self) -> Result<(Vec<Props<'static>>, bool)> {
        let Item::Sheet(sheet) = self.item() else {
            return Ok((Vec::new(), false));
        };
        if !sheet.handle.is_grid() {
            return Ok((Vec::new(), false));
        }
        use litchi_xlsx::workbook::worksheet::DataBarMarkup;
        let markup = match &sheet.handle {
            SheetHandle::Eager { sheet, .. } => sheet.data_bar_markup()?,
            SheetHandle::Source { sheet } => sheet.data_bar_markup()?,
        };
        let same_color = match markup {
            DataBarMarkup::Absent => return Ok((Vec::new(), false)),
            DataBarMarkup::Other => return Ok((Vec::new(), true)),
            DataBarMarkup::Candidate { same_color } => same_color,
        };
        // Priority and position of a bar, and the bar while it can replay.
        let mut bars = BTreeMap::new();
        let features = list(self.file(), sheet, Kind::Cf)?;
        for feature in &features {
            let Data::Cf(cf) = &feature.data else {
                continue;
            };
            for (index, rule) in cf.formatting.rules.iter().enumerate() {
                if !matches!(rule.payload, Some(Payload::DataBar(_))) {
                    continue;
                }
                if let Association::EnhancesCore { priority } = rule.extension_association {
                    let id = rule.extension_id.as_ref();
                    if let Some(slot) = bars.get_mut(&priority)
                        && (id.is_some_and(|id| same_color.contains(id))
                            || !matches!(slot, Some((owner, _)) if *owner == &cf.formatting.ranges))
                    {
                        *slot = None;
                    }
                } else {
                    let props = (index == 0 && rule.source == Source::Core)
                        .then(|| replay(cf))
                        .flatten();
                    bars.insert(
                        // Independent extension rules carry a priority too.
                        rule.priority.unwrap_or(i32::MAX),
                        props.map(|props| (&cf.formatting.ranges, props)),
                    );
                }
            }
        }
        let skipped = bars.values().any(Option::is_none);
        Ok((
            bars.into_values()
                .flatten()
                .map(|(_, props)| props)
                .collect(),
            skipped,
        ))
    }
}

fn rgb(color: &Color) -> Option<String> {
    let v = color.rgb?;
    (v.alpha() == 255 && color.tint.is_none())
        .then(|| format!("#{:02X}{:02X}{:02X}", v.red(), v.green(), v.blue()))
}

fn replay(cf: &CfData) -> Option<Props<'static>> {
    let rule = cf.formatting.rules.first()?;
    let Payload::DataBar(base) = rule.payload.as_ref()? else {
        return None;
    };
    let ext = cf.bar.as_ref()?;
    if cf.formatting.pivot
        || rule.differential_format.is_some()
        || ext.border
        || !ext.gradient
        || base.show_value != ext.show_value
    {
        return None;
    }
    let mut props = Props::new()
        .with(Key::wire("ref"), ranges(&cf.formatting))
        .with(Key::wire("color"), rgb(&base.colors.first()?.color)?)
        .with(Key::wire("minLength"), i64::from(ext.min_length))
        .with(Key::wire("maxLength"), i64::from(ext.max_length))
        .with(Key::wire("showValue"), base.show_value)
        .with(Key::wire("stopIfTrue"), rule.stop_if_true)
        .with(Key::wire("direction"), ext.direction.as_str())
        .with(Key::wire("axisPosition"), ext.axis_position.as_str());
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
            {
                return None;
            }
            props.push(Key::wire(key), format!("{}:{value}", v.kind.as_str()));
        } else if v.kind != [ValueKind::Min, ValueKind::Max][i] {
            return None;
        }
    }
    for (key, role) in [
        ("negativeColor", ColorRole::NegativeFill),
        ("axisColor", ColorRole::Axis),
    ] {
        if role == ColorRole::Axis
            && ext.axis_position == litchi_xlsx::conditional_formatting::Axis::None
        {
            continue;
        }
        let color = &ext.colors.iter().find(|c| c.role == role)?.color;
        props.push(Key::wire(key), rgb(color)?);
    }
    Some(props)
}
