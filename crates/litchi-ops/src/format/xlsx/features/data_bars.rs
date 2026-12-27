//! Project a linked data bar once, from its classic rule. The extension
//! rule has no independently replayable priority.
use super::{CfData, CfKey, Data, Item, Kind, Node, SheetHandle, Value, cf_value, list};
use crate::{Key, PropValue, Props, Result};
use litchi_xlsx::conditional_formatting::{
    Association, Axis, ColorRole, NamedColor, Payload, Source, ValueKind,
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
        let features = list(self.file(), sheet, Kind::Cf)?;
        let rules = || {
            features
                .iter()
                .filter_map(|feature| match &feature.data {
                    Data::Cf(cf) => Some(cf),
                    _ => None,
                })
                .flat_map(|cf| cf.formatting.rules.iter().map(move |rule| (cf, rule)))
                .filter(|(_, rule)| matches!(rule.payload, Some(Payload::DataBar(_))))
        };
        // The bars that can replay, and all by priority.
        let mut bars = Vec::new();
        let mut order = Vec::new();
        for (cf, rule) in rules() {
            if !matches!(rule.extension_association, Association::EnhancesCore { .. }) {
                let addressed = rule.source == Source::Core
                    && cf
                        .formatting
                        .rules
                        .first()
                        .is_some_and(|r| std::ptr::eq(r, rule));
                order.push((rule.priority.unwrap_or(0) as usize, bars.len()));
                bars.push(
                    addressed
                        .then(|| replay(cf))
                        .flatten()
                        .map(|props| (&cf.formatting.ranges, props)),
                );
            }
        }
        order.sort_unstable();
        for (cf, rule) in rules() {
            if let Association::EnhancesCore { priority } = rule.extension_association
                && let Ok(at) = order.binary_search_by_key(&(priority as usize), |(n, _)| *n)
            {
                let bar = &mut bars[order[at].1];
                bar.take_if(|(ranges, _)| {
                    **ranges != cf.formatting.ranges
                        || rule
                            .extension_id
                            .as_ref()
                            .is_some_and(|id| same_color.contains(id))
                });
            }
        }
        let skipped = bars.iter().any(Option::is_none);
        let props = order.iter().filter_map(|(_, at)| Some(bars[*at].take()?.1));
        Ok((props.collect(), skipped))
    }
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
        let value = match cf_value(cf, *key) {
            None => continue,
            Some(Value::Bool(on)) => PropValue::Bool(on),
            Some(Value::Int(n)) => PropValue::Int(n),
            Some(value) => PropValue::Text(value.to_string().into()),
        };
        props.push(Key::wire(*name), value);
    }
    Some(props)
}
