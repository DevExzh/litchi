//! Linked SpreadsheetML and Office 2010 data bars, staged per worksheet.
use std::collections::{BTreeMap, HashMap, btree_map::Entry};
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

/// Why a stored rule cannot take the settings.
type Reason = &'static str;
const OTHER_RULE: Reason = "the conditional format is not a data bar";
const LINK_ID: Reason = "the data bar's extension id is missing, repeated or has no match";
const RANGES: Reason = "the data bar and its extension cover different ranges";
const COLORS: Reason = "the data bar stores a negative or axis color more than once";
const ALTERNATE: Reason = "the worksheet holds alternate content";
const MARKUP: Reason = "the worksheet's data-bar extension markup is not supported";

fn refuse(reason: Reason) -> Error {
    Error::refused(
        litchi_core::edit::RefusalKind::UnsupportedContent,
        "set_data_bar_style",
        reason,
    )
}

fn unsupported() -> Error {
    refuse(MARKUP)
}

/// Office 2010 data-bar settings. An omitted field preserves its current value.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub struct DataBarStyle {
    /// Opaque fill for negative values.
    pub negative: Option<Rgb>,
    /// Opaque color of the visible axis.
    pub axis: Option<Rgb>,
    /// Axis placement. Hiding the axis removes its color.
    pub position: Option<Axis>,
    /// Display direction.
    pub direction: Option<Direction>,
}

impl DataBarStyle {
    fn read(bar: &DataBar) -> std::result::Result<Self, Reason> {
        let color = |role| {
            let mut colors = bar.colors.iter().filter(|c| c.role == role);
            let rgb = colors.next().and_then(|c| c.color.rgb);
            if colors.next().is_some() {
                return Err(COLORS);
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

    /// `tinted` tells that the stored axis color is not a plain RGB value.
    fn merge(self, change: Self, tinted: bool) -> Result<Self> {
        let position = change.position.or(self.position);
        let hidden = self.position == Some(Axis::None);
        let hide = position == Some(Axis::None);
        // Some producers keep the color of a hidden axis. Repeating it is
        // not a conflict, and other edits leave it alone.
        if hide && change.axis.is_some() && !(hidden && change.axis == self.axis)
            || [change.negative, change.axis]
                .into_iter()
                .flatten()
                .any(|c| c.alpha() != 255)
        {
            return Err(invalid(
                "data-bar colors must be opaque and a hidden axis cannot have a color",
            ));
        }
        let mut axis = change.axis.or(self.axis);
        if hide && !hidden {
            axis = None;
        } else if hidden && !hide && !tinted {
            axis = axis.or(Some(Rgb::new(0, 0, 0)));
        }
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
        _ => Err(refuse(OTHER_RULE)),
    }
}

/// Edits to the data bars of a workbook. Each sheet is parsed once for the
/// run and its changes are spliced together at commit.
#[derive(Debug)]
pub struct DataBars {
    edit: Edit,
    plans: BTreeMap<usize, Plan>,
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

/// A classic data bar and the settings of its extension.
#[derive(Debug, Default)]
struct Binding {
    original: Option<DataBarStyle>,
    staged: Option<DataBarStyle>,
    /// Edits of this bar are refused; the others stay editable.
    damage: Option<Reason>,
    tinted_axis: bool,
}

impl Edit {
    /// Start a run of changes to classic data bars and their Office 2010 extensions.
    pub fn data_bars(self) -> DataBars {
        DataBars {
            edit: self,
            plans: BTreeMap::new(),
        }
    }
}

impl DataBars {
    fn plan(&mut self, sheet: usize) -> Result<&mut Plan> {
        Ok(match self.plans.entry(sheet) {
            Entry::Occupied(plan) => plan.into_mut(),
            Entry::Vacant(place) => place.insert(Plan::read(&self.edit, sheet)?),
        })
    }

    /// The number of conditional formats the worksheet at `sheet` holds in this run.
    pub fn len(&mut self, sheet: usize) -> Result<usize> {
        let plan = self.plan(sheet)?;
        Ok(plan.core.len() + plan.extensions.len())
    }

    /// Append one classic data-bar rule to the worksheet at `sheet` with the
    /// next available priority. Returns the zero-based position of the
    /// classic conditional format.
    pub fn append(
        &mut self,
        sheet: usize,
        mut group: Formatting,
        style: DataBarStyle,
    ) -> Result<usize> {
        let [rule] = group.rules.as_mut_slice() else {
            return Err(refuse(OTHER_RULE));
        };
        let data = bar(rule)?;
        if rule.rule_type != Some(Kind::DataBar)
            || data.colors.len() != 1
            || data.thresholds.len() != 2
            || group.pivot
        {
            return Err(refuse(OTHER_RULE));
        }
        let plan = self.plan(sheet)?;
        let index = plan.core.len();
        LimitKind::Formats.check(index + 1)?;
        let priority = plan
            .priority
            .checked_add(1)
            .ok_or_else(|| invalid("rule priorities exhausted"))?;
        rule.priority = Some(priority);
        let staged = Some(initial().merge(style, false)?);
        plan.core.push(group);
        plan.priority = priority;
        plan.bars.insert(
            priority,
            Binding {
                staged,
                ..Binding::default()
            },
        );
        plan.extensions.push(Some(priority));
        Ok(index)
    }

    /// Style the first rule of the conditional format at `index` of the
    /// worksheet at `sheet`. Returns whether this changes the staged rule.
    pub fn set(&mut self, sheet: usize, index: usize, style: DataBarStyle) -> Result<bool> {
        let plan = self.plan(sheet)?;
        let priority = if let Some(group) = plan.core.get(index) {
            let rule = group.rules.first().ok_or_else(|| refuse(OTHER_RULE))?;
            bar(rule)?;
            rule.priority
        } else {
            plan.extensions
                .get(index - plan.core.len())
                .copied()
                .flatten()
        };
        plan.set(priority.ok_or_else(|| refuse(LINK_ID))?, style)
    }

    /// Publish the complete run as one reversible edit.
    pub fn commit(mut self) -> Result<Commit> {
        for (sheet, plan) in self.plans {
            plan.apply(&mut self.edit, sheet)?;
        }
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
            return Err(refuse(ALTERNATE));
        }
        let formats = parse_conditional_formattings(xml, edit.differentials()?.1)?;
        let mut ids = HashMap::<_, usize>::new();
        let mut priority = 0;
        for rule in formats.iter().flat_map(|group| &group.rules) {
            priority = priority.max(rule.priority.unwrap_or(0));
            if let Some(id) = &rule.extension_id {
                *ids.entry((rule.source, id.to_ascii_uppercase()))
                    .or_default() += 1;
            }
        }
        let unique = |id: &str| {
            !id.is_empty()
                && [Source::Core, Source::Office2010]
                    .into_iter()
                    .all(|source| ids.get(&(source, id.to_ascii_uppercase())) == Some(&1))
        };
        let mut core = Vec::<Formatting>::new();
        let mut extensions = Vec::new();
        let mut bars = HashMap::<i32, Binding>::new();
        let mut owners = HashMap::new();
        for group in formats {
            let classic = group.rules.iter().all(|r| r.source == Source::Core);
            if classic && !extensions.is_empty() {
                return Err(unsupported());
            }
            for rule in &group.rules {
                let Some(Payload::DataBar(data)) = &rule.payload else {
                    continue;
                };
                if classic {
                    if let Some(priority) = rule.priority {
                        let id = rule.extension_id.as_deref();
                        let damage = id.is_some_and(|id| !unique(id)).then_some(LINK_ID);
                        bars.insert(
                            priority,
                            Binding {
                                damage,
                                ..Binding::default()
                            },
                        );
                        owners.insert(priority, core.len());
                    }
                } else if let Association::EnhancesCore { priority } = rule.extension_association
                    && let Some(binding) = bars.get_mut(&priority)
                    && binding.damage.is_none()
                {
                    match DataBarStyle::read(data) {
                        _ if core[owners[&priority]].ranges != group.ranges => {
                            binding.damage = Some(RANGES);
                        },
                        Ok(style) => {
                            binding.original = Some(style);
                            binding.tinted_axis = style.axis.is_none()
                                && data.colors.iter().any(|c| c.role == ColorRole::Axis);
                        },
                        Err(reason) => binding.damage = Some(reason),
                    }
                }
            }
            if classic {
                core.push(group);
            } else {
                extensions.push(match group.rules.first().map(|r| r.extension_association) {
                    Some(Association::EnhancesCore { priority }) => Some(priority),
                    _ => None,
                });
            }
        }
        // An id that differs only by case names no rule for the reader.
        for rule in core.iter().flat_map(|group| &group.rules) {
            if rule.extension_id.is_some()
                && let Some(binding) = rule.priority.and_then(|n| bars.get_mut(&n))
                && binding.original.is_none()
            {
                binding.damage.get_or_insert(LINK_ID);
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
        let binding = self
            .bars
            .get_mut(&priority)
            .ok_or_else(|| refuse(OTHER_RULE))?;
        if let Some(reason) = binding.damage {
            return Err(refuse(reason));
        }
        if change == DataBarStyle::default() {
            return Ok(false);
        }
        let before = binding.staged.or(binding.original);
        let after = before
            .unwrap_or_else(initial)
            .merge(change, binding.tinted_axis)?;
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
                    if DataBarStyle::read(bar(rule)?) != Ok(expected) {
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
        .find(|rule| {
            rule.extension_id
                .as_deref()
                .is_some_and(|s| s.eq_ignore_ascii_case(id))
        })
        .and_then(|r| r.priority)
        .ok_or_else(|| refuse(LINK_ID))?;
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
