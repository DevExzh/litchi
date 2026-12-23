//! Project a linked data bar once, from its classic rule. The extension
//! rule has no independently replayable priority.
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
