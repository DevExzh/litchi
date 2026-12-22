//! Linked SpreadsheetML and Office 2010 data bars, staged per worksheet.
use std::collections::{HashMap, HashSet};
use std::fmt::Write as _;

use litchi_core::id::generate_guid_braced;
use quick_xml::escape::escape;

use super::{Commit, Edit, LimitKind, Rgb};
use crate::conditional_formatting::{
    Association, Axis, ColorRole, DataBar, Direction, Formatting, Kind, Payload, Rule, Source,
    package, parse_conditional_formattings,
};
use crate::error::{Error, Result, invalid};

mod markup;

const X14: &str = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
const XM: &str = "http://schemas.microsoft.com/office/excel/2006/main";
const LINK: &str = "{B025F937-C7B1-47D3-B67F-A62EFF666E3E}";
const COLLECTION: &str = "{78C0D931-6437-407D-A8EE-F0AAD7539E65}";

fn unsupported() -> Error {
    Error::refused(
        litchi_core::edit::RefusalKind::UnsupportedContent,
        "set_data_bar_style",
        "expected a data bar with an unambiguous extension and matching ranges",
    )
}

/// Office 2010 data-bar settings. An omitted field preserves its current value.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub struct DataBarStyle {
    /// Opaque fill for negative values.
    pub negative: Option<Rgb>,
    /// Opaque color of the visible axis.
    pub axis: Option<Rgb>,
    /// Axis placement. A hidden axis has no color.
    pub position: Option<Axis>,
    /// Display direction.
    pub direction: Option<Direction>,
}

impl DataBarStyle {
    fn read(bar: &DataBar) -> Result<Self> {
        let color = |role| {
            let mut colors = bar.colors.iter().filter(|c| c.role == role);
            let rgb = colors.next().and_then(|c| c.color.rgb);
            if colors.next().is_some() {
                return Err(unsupported());
            }
            Ok(rgb.map(|v| Rgb::new(v.red(), v.green(), v.blue())))
        };
        Ok(Self {
            negative: color(ColorRole::NegativeFill)?,
            axis: color(ColorRole::Axis)?,
            position: Some(bar.axis_position),
            direction: Some(bar.direction),
        })
    }

    fn merge(self, change: Self) -> Result<Self> {
        let position = change.position.or(self.position);
        if position == Some(Axis::None) && change.axis.is_some()
            || [change.negative, change.axis]
                .into_iter()
                .flatten()
                .any(|c| c.alpha() != 255)
        {
            return Err(invalid(
                "data-bar colors must be opaque and a hidden axis cannot have a color",
            ));
        }
        let axis = match position {
            Some(Axis::None) => None,
            _ if self.position == Some(Axis::None) => {
                Some(change.axis.unwrap_or(Rgb::new(0, 0, 0)))
            },
            _ => change.axis.or(self.axis),
        };
        Ok(Self {
            negative: change.negative.or(self.negative),
            axis,
            position,
            direction: change.direction.or(self.direction),
        })
    }
}

fn bar(rule: &Rule) -> Result<&DataBar> {
    match &rule.payload {
        Some(Payload::DataBar(bar)) => Ok(bar),
        _ => Err(unsupported()),
    }
}

/// Edits to the data bars of one worksheet. The sheet is parsed once for
/// the run and all changes are spliced together at commit.
#[derive(Debug)]
pub struct DataBars {
    edit: Edit,
    sheet: usize,
    plan: Plan,
}

#[derive(Debug)]
struct Plan {
    core: Vec<Formatting>,
    original: usize,
    // Some producers put several linked rules in a single extension group.
    // The facade addresses a group's first rule, just as for a classic group.
    extensions: Vec<Option<i32>>,
    priority: i32,
    bars: HashMap<i32, Binding>,
}

#[derive(Debug)]
struct Binding {
    group: usize,
    original: Option<DataBarStyle>,
    staged: Option<DataBarStyle>,
}

impl Edit {
    /// Start a run of changes to classic data bars and their Office 2010 extensions.
    pub fn data_bars(self, sheet: usize) -> Result<DataBars> {
        let plan = Plan::read(&self, sheet)?;
        Ok(DataBars {
            edit: self,
            sheet,
            plan,
        })
    }
}

impl DataBars {
    /// Append one classic data-bar rule with the next available priority.
    /// Returns the zero-based position of the classic conditional format.
    pub fn append(&mut self, mut group: Formatting, style: DataBarStyle) -> Result<usize> {
        let [rule] = group.rules.as_mut_slice() else {
            return Err(unsupported());
        };
        let data = bar(rule)?;
        if rule.rule_type != Some(Kind::DataBar)
            || data.colors.len() != 1
            || data.thresholds.len() != 2
            || group.pivot
        {
            return Err(unsupported());
        }
        let index = self.plan.core.len();
        LimitKind::Formats.check(index + 1)?;
        let priority = self
            .plan
            .priority
            .checked_add(1)
            .ok_or_else(|| invalid("rule priorities exhausted"))?;
        rule.priority = Some(priority);
        let value = initial().merge(style)?;
        self.plan.core.push(group);
        self.plan.priority = priority;
        self.plan.bars.insert(
            priority,
            Binding {
                group: index,
                original: None,
                staged: Some(value),
            },
        );
        self.plan.extensions.push(Some(priority));
        Ok(index)
    }

    /// Style the first rule of the classic conditional format at `index`.
    /// Returns whether this assignment changes the staged rule.
    pub fn set(&mut self, index: usize, style: DataBarStyle) -> Result<bool> {
        let priority = if let Some(group) = self.plan.core.get(index) {
            let rule = group.rules.first().ok_or_else(unsupported)?;
            bar(rule)?;
            let priority = rule.priority.ok_or_else(unsupported)?;
            if rule.extension_id.is_some()
                && self
                    .plan
                    .bars
                    .get(&priority)
                    .is_none_or(|b| b.original.is_none())
            {
                return Err(unsupported());
            }
            priority
        } else {
            self.plan
                .extensions
                .get(index - self.plan.core.len())
                .copied()
                .flatten()
                .ok_or_else(unsupported)?
        };
        self.plan.set(priority, style)
    }

    /// Publish the complete run as a reversible worksheet edit.
    pub fn commit(mut self) -> Result<Commit> {
        self.plan.apply(&mut self.edit, self.sheet)?;
        self.edit.commit()
    }
}

fn initial() -> DataBarStyle {
    DataBarStyle {
        negative: Some(Rgb::new(255, 0, 0)),
        axis: Some(Rgb::new(0, 0, 0)),
        position: Some(Axis::Automatic),
        direction: Some(Direction::Context),
    }
}

impl Plan {
    fn read(edit: &Edit, sheet: usize) -> Result<Self> {
        let uri = edit.staged.worksheet(sheet)?;
        let xml = edit.staged.blob(&uri)?;
        if memchr::memmem::find(xml, b"AlternateContent").is_some() {
            return Err(unsupported());
        }
        let formats = parse_conditional_formattings(xml, edit.differentials()?.1)?;
        let mut core = Vec::new();
        let mut extensions = Vec::new();
        let mut bars = HashMap::new();
        let mut priority = 0;
        let mut ids = HashSet::new();
        for group in formats {
            for rule in &group.rules {
                priority = priority.max(rule.priority.unwrap_or(0));
                if let Some(id) = &rule.extension_id
                    && !ids.insert((rule.source, id.to_ascii_uppercase()))
                {
                    return Err(unsupported());
                }
            }
            let first = group.rules.first().ok_or_else(unsupported)?;
            if first.source == Source::Core {
                if !extensions.is_empty() {
                    return Err(unsupported());
                }
                for rule in &group.rules {
                    if let Some(priority) = rule.priority
                        && matches!(rule.payload, Some(Payload::DataBar(_)))
                    {
                        bars.insert(
                            priority,
                            Binding {
                                group: core.len(),
                                original: None,
                                staged: None,
                            },
                        );
                    }
                }
                core.push(group);
            } else {
                extensions.push(match first.extension_association {
                    Association::EnhancesCore { priority } => Some(priority),
                    _ => None,
                });
                for rule in &group.rules {
                    if let Association::EnhancesCore { priority } = rule.extension_association
                        && let Some(Payload::DataBar(data)) = &rule.payload
                    {
                        let binding = bars.get_mut(&priority).ok_or_else(unsupported)?;
                        if core[binding.group].ranges != group.ranges
                            || rule.extension_id.as_deref() == Some("")
                        {
                            return Err(unsupported());
                        }
                        binding.original = Some(DataBarStyle::read(data)?);
                    }
                }
            }
        }
        Ok(Self {
            original: core.len(),
            core,
            extensions,
            priority,
            bars,
        })
    }

    fn set(&mut self, priority: i32, change: DataBarStyle) -> Result<bool> {
        if change == DataBarStyle::default() {
            return Ok(false);
        }
        let binding = self.bars.get_mut(&priority).ok_or_else(unsupported)?;
        let before = binding.staged.or(binding.original);
        let after = before.unwrap_or_else(initial).merge(change)?;
        if before == Some(after) {
            return Ok(false);
        }
        if before.is_none() {
            self.extensions.push(Some(priority));
        }
        binding.staged = Some(after);
        Ok(true)
    }

    fn apply(self, edit: &mut Edit, sheet: usize) -> Result<bool> {
        let pending = self.bars.values().filter(|b| b.staged.is_some()).count();
        if pending == 0 {
            return Ok(false);
        }
        let uri = edit.staged.worksheet(sheet)?;
        let xml = edit.staged.blob(&uri)?;
        let count = edit.differentials()?.1;
        let updated = markup::splice(xml, &self, count)?;
        let mut verified = 0;
        for group in parse_conditional_formattings(&updated, count)? {
            for rule in &group.rules {
                if let Association::EnhancesCore { priority } = rule.extension_association
                    && let Some(expected) = self.bars.get(&priority).and_then(|b| b.staged)
                {
                    if DataBarStyle::read(bar(rule)?)? != expected {
                        return Err(unsupported());
                    }
                    verified += 1;
                }
            }
        }
        if verified != pending {
            return Err(unsupported());
        }
        edit.staged.replace_blob(&uri, updated)
    }
}

pub(super) fn linked(edit: &mut Edit, sheet: usize, id: &str, style: DataBarStyle) -> Result<bool> {
    let mut plan = Plan::read(edit, sheet)?;
    let priority = plan
        .core
        .iter()
        .flat_map(|g| &g.rules)
        .find(|rule| rule.extension_id.as_deref() == Some(id))
        .and_then(|r| r.priority)
        .filter(|p| plan.bars.get(p).is_some_and(|b| b.original.is_some()))
        .ok_or_else(unsupported)?;
    plan.set(priority, style)?;
    plan.apply(edit, sheet)
}

fn link(prefix: &str, id: &str) -> String {
    format!(r#"<{prefix}ext uri="{LINK}" xmlns:x14="{X14}"><x14:id>{id}</x14:id></{prefix}ext>"#)
}

fn extension(group: &Formatting, id: &str, style: DataBarStyle) -> Result<String> {
    let data = bar(&group.rules[0])?;
    if group.pivot || data.min_length > data.max_length || data.max_length > 100 {
        return Err(unsupported());
    }
    let mut out = format!(
        r#"<x14:conditionalFormatting xmlns:x14="{X14}" xmlns:xm="{XM}"><x14:cfRule type="dataBar" id="{id}"><x14:dataBar minLength="{}" maxLength="{}" showValue="{}" direction="{}" axisPosition="{}">"#,
        data.min_length,
        data.max_length,
        u8::from(data.show_value),
        style.direction.unwrap_or(Direction::Context).as_str(),
        style.position.unwrap_or(Axis::Automatic).as_str()
    );
    for threshold in &data.thresholds {
        let kind = threshold.kind.as_str();
        write!(out, r#"<x14:cfvo type="{kind}""#).expect("writing to a String cannot fail");
        if !threshold.greater_than_or_equal {
            out.push_str(r#" gte="0""#);
        }
        if let Some(value) = &threshold.value
            && !matches!(kind, "min" | "max")
        {
            write!(out, "><xm:f>{}</xm:f></x14:cfvo>", escape(value))
                .expect("writing to a String cannot fail");
        } else {
            out.push_str("/>");
        }
    }
    for (name, color) in [
        ("negativeFillColor", style.negative),
        ("axisColor", style.axis),
    ] {
        if let Some(rgb) = color {
            write!(out, r#"<x14:{name} rgb="{rgb}"/>"#).expect("writing to a String cannot fail");
        }
    }
    out.push_str("</x14:dataBar></x14:cfRule><xm:sqref>");
    for (index, range) in group.ranges.iter().enumerate() {
        if index > 0 {
            out.push(' ');
        }
        out.push_str(&escape(range.as_str()));
    }
    out.push_str("</xm:sqref></x14:conditionalFormatting>");
    Ok(out)
}
