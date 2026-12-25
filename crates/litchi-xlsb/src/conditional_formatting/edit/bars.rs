//! Negative color, axis and direction of a classic data bar.
//!
//! The settings live in an Office 2010 extension rule
//! (`BrtBeginCFRule14`) that a `BrtCFRuleExt` identifier links to the
//! classic rule ([MS-XLSB] 2.1.7.62 and 2.4.25). A classic rule without an
//! extension gets one when a setting needs it.

use super::{Edit, map_authoring_error};
use crate::conditional_formatting::codec::{serialize_rule_extension_guid, write_bar14_colors};
use crate::conditional_formatting::{
    AxisPosition14, Bar14, Color, Direction14, Formatting, RecordKind, Rule, RuleMetadata, RuleType,
};
use crate::package::error::{Error, Result};
use crate::part_edit::{Rank, SheetLayout, invalid, splice};
use crate::raw::{Encoder, Limits, Records, kind};
use std::ops::Range;

/// Data-bar settings of the Office 2010 extension. An omitted field keeps
/// its current value.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub struct BarStyle {
    /// Fill of negative values as `0xRRGGBB`.
    pub negative: Option<u32>,
    /// Color of the visible axis as `0xRRGGBB`.
    pub axis: Option<u32>,
    /// Axis placement. Hiding the axis removes its color.
    pub position: Option<AxisPosition14>,
    /// Display direction.
    pub direction: Option<Direction14>,
}

const NO_LINK: &str = "the data bar's extension id is missing, repeated or has no match";

#[cold]
fn refuse(reason: &'static str) -> Error {
    Error::refused(
        litchi_core::edit::RefusalKind::UnsupportedContent,
        "set_bar_style",
        reason,
    )
}

fn opaque(rgb: u32) -> Color {
    Color::from_argb(0xFF00_0000 | rgb)
}

impl BarStyle {
    /// Change `bar`. Returns whether anything differs.
    fn apply(self, bar: &mut Bar14) -> Result<bool> {
        let mut changed = false;
        if let Some(position) = self.position {
            changed |= bar.axis_position != position;
            bar.axis_position = position;
        }
        let hidden = bar.axis_position == AxisPosition14::None;
        if hidden && self.axis.is_some()
            || [self.negative, self.axis]
                .into_iter()
                .flatten()
                .any(|rgb| rgb > 0x00FF_FFFF)
        {
            return Err(invalid(
                "data-bar colors must be opaque and a hidden axis cannot have a color",
            ));
        }
        // A color that already reads as the requested one keeps its record.
        let mut change = |held: &mut Option<Color>, rgb: Option<u32>| {
            if let Some(rgb) = rgb
                && held.and_then(|color| color.argb) != Some(0xFF00_0000 | rgb)
            {
                *held = Some(opaque(rgb));
                changed = true;
            }
        };
        change(&mut bar.negative_color, self.negative);
        if hidden {
            changed |= bar.axis_color.take().is_some();
        } else {
            // A visible axis without a color is black.
            let color = self.axis.or(bar.axis_color.is_none().then_some(0));
            change(&mut bar.axis_color, color);
        }
        let custom = bar.negative_color.is_some();
        changed |= bar.custom_negative_fill != custom;
        bar.custom_negative_fill = custom;
        if let Some(direction) = self.direction {
            changed |= bar.direction != direction;
            bar.direction = direction;
        }
        Ok(changed)
    }
}

/// The byte spans of the records an edit of one bar touches.
#[derive(Default)]
struct Spans {
    /// From after the two thresholds to the end of the extension bar.
    colors: Range<usize>,
    header: Range<usize>,
}

/// Find the extension bar of the rule that `guid` identifies.
fn extension(bytes: &[u8], guid: &[u8; 16], limits: Limits) -> Result<Option<Spans>> {
    let mut found = None;
    let mut spans = Spans::default();
    let mut wanted = false;
    let mut thresholds = 0;
    let mut records = Records::new(bytes, limits);
    while let Some(record) = records.step() {
        let record = record?;
        let span = record.offset()..records.offset();
        match record.kind() {
            kind::BEGIN_CF_RULE14 => {
                wanted = Rule::is_extension14(record.payload(), guid, limits);
                thresholds = 0;
            },
            kind::BEGIN_DATABAR14 if wanted => spans.header = span,
            kind::CFVO14 if wanted => {
                thresholds += 1;
                spans.colors.start = span.end;
            },
            kind::END_DATABAR14 if wanted => {
                spans.colors.end = span.start;
                if thresholds != 2 || found.replace(std::mem::take(&mut spans)).is_some() {
                    return Err(refuse(NO_LINK));
                }
            },
            _ => {},
        }
    }
    Ok(found)
}

/// The end of the rule at `rule` of the collection at `span`, before its
/// end record.
fn rule_end(bytes: &[u8], span: Range<usize>, rule: usize, limits: Limits) -> Result<usize> {
    let mut left = rule;
    let mut records = Records::new(&bytes[span.clone()], limits);
    while let Some(record) = records.step() {
        let record = record?;
        if record.kind() == kind::END_CF_RULE {
            if left == 0 {
                return Ok(span.start + record.offset());
            }
            left -= 1;
        }
    }
    Err(invalid("the conditional format has no rule"))
}

/// The extension collection that holds only the rule `guid` identifies,
/// with its wrapper when nothing else is inside.
fn extension_group(bytes: &[u8], guid: &[u8; 16], limits: Limits) -> Result<Range<usize>> {
    let layout = SheetLayout::scan_with_limits(bytes, limits)?;
    for unit in layout.units_of(kind::FRT_BEGIN) {
        let (mut start, mut rules, mut groups, mut found) = (0, 0, 0, None);
        let mut matched = false;
        let mut records = Records::new(&bytes[unit.span.clone()], limits);
        while let Some(record) = records.step() {
            let record = record?;
            match record.kind() {
                kind::BEGIN_COND_FORMATTING14 => {
                    (start, rules, matched) = (record.offset(), 0, false);
                    groups += 1;
                },
                kind::BEGIN_CF_RULE14 => {
                    rules += 1;
                    matched |= Rule::is_extension14(record.payload(), guid, limits);
                },
                kind::END_COND_FORMATTING14 if matched => {
                    if rules != 1 {
                        return Err(refuse(
                            "the data bar's extension is stored together with other rules",
                        ));
                    }
                    found = Some(unit.span.start + start..unit.span.start + records.offset());
                },
                _ => {},
            }
        }
        if let Some(span) = found {
            return Ok(if groups == 1 { unit.span.clone() } else { span });
        }
    }
    Err(refuse(NO_LINK))
}

/// Where a new extension collection goes, whether it needs its own wrapper,
/// and whether the wrapper would directly follow a classic format.
/// `FRTWORKSHEET` starts with the conditional formats.
fn extension_site(bytes: &[u8], limits: Limits) -> Result<(usize, bool, bool)> {
    let layout = SheetLayout::scan_with_limits(bytes, limits)?;
    let mut first = None;
    for unit in layout.units_of(kind::FRT_BEGIN) {
        first.get_or_insert(unit.span.start);
        let mut held = false;
        let mut records = Records::new(&bytes[unit.span.clone()], limits);
        while let Some(record) = records.step() {
            let record = record?;
            held |= record.kind() == kind::BEGIN_COND_FORMATTINGS;
            if held && record.kind() == kind::END_COND_FORMATTINGS {
                return Ok((unit.span.start + record.offset(), false, false));
            }
        }
    }
    let site = first.unwrap_or_else(|| layout.insertion(Rank::FutureRecords));
    let adjacent = layout
        .units_of(kind::BEGIN_COND_FORMATTING)
        .any(|unit| unit.span.end == site);
    Ok((site, true, adjacent))
}

impl Edit {
    /// Style the first rule, a data bar, of the classic conditional format
    /// at `index`. Returns whether anything changed.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing format, another kind of rule, a color
    /// for a hidden axis, an ambiguous extension or a changed edit of a
    /// signed workbook.
    pub fn set_bar_style(&mut self, sheet: usize, index: usize, style: BarStyle) -> Result<bool> {
        if style == BarStyle::default() {
            return Ok(false);
        }
        let uri = self.staged.worksheet(sheet)?;
        let limits = self.staged.raw_limits();
        let formats = self.staged.feature_pass(&uri, sheet)?.formats;
        let classic = formats
            .iter()
            .filter(|format| format.record_kind == RecordKind::Classic)
            .nth(index)
            .ok_or_else(|| invalid("the conditional format is missing"))?;
        let rule = classic
            .rules
            .first()
            .filter(|rule| rule.rule_type == RuleType::DataBar)
            .ok_or_else(|| refuse("the conditional format is not a data bar"))?;
        let Some(guid) = rule.classic_extension_guid else {
            let mut bar = fresh_extension(rule)?;
            style.apply(&mut bar)?;
            let guid = litchi_core::id::generate_guid_bytes();
            return self.link_bar(sheet, (index, 0), classic, bar, guid);
        };
        let mut bar = linked_bar(&formats, classic, &guid)?.clone();
        if !style.apply(&mut bar)? {
            return Ok(false);
        }
        let bytes = self.staged.blob(&uri)?;
        let spans = extension(bytes, &guid, limits)?.ok_or_else(|| refuse(NO_LINK))?;
        let mut colors = Vec::new();
        write_bar14_colors(&mut Encoder::new(&mut colors, limits), &bar)
            .map_err(map_authoring_error)?;
        let header = bar.serialize_header(limits).map_err(map_authoring_error)?;
        let header = crate::part_edit::record_with_limits(kind::BEGIN_DATABAR14, &header, limits)?;
        // The later span first, so that the earlier offsets stay valid.
        let updated = splice(&splice(bytes, spans.colors, &colors), spans.header, &header);
        self.staged.replace_worksheet(&uri, updated)
    }

    /// Link the rule at `at` (format, rule) of `classic` to `bar`.
    fn link_bar(
        &mut self,
        sheet: usize,
        at: (usize, usize),
        classic: &Formatting,
        bar: Bar14,
        guid: [u8; 16],
    ) -> Result<bool> {
        let rule = &classic.rules[at.1];
        let mut linked = Rule::new(RuleType::DataBar, rule.priority);
        linked.extension14 = Some(RuleMetadata {
            priority: -1,
            unused: 0,
            guid,
            guid_present: true,
            linked_classic_priority: None,
        });
        linked.template = 0;
        linked.data_bar14 = Some(bar.clone());
        let mut group = Formatting::new_extension14(classic.ranges.clone());
        group.pivot_only = classic.pivot_only;
        group.add_rule(linked);

        let uri = self.staged.worksheet(sheet)?;
        let limits = self.staged.raw_limits();
        let bytes = self.staged.blob(&uri)?;
        let (site, wrap, adjacent) = extension_site(bytes, limits)?;
        let mut encoded = Vec::new();
        let mut writer = Encoder::new(&mut encoded, limits);
        if adjacent {
            // Excel cannot open a sheet whose extension records directly
            // follow a classic format. These are its default print options.
            writer.write_record(kind::PRINT_OPTIONS, &[0x10, 0])?;
        }
        if wrap {
            writer.write_record(kind::FRT_BEGIN, &[2, 14, 0, 0])?;
            writer.write_record(kind::BEGIN_COND_FORMATTINGS, &[])?;
        }
        group
            .write_records(&mut writer)
            .map_err(map_authoring_error)?;
        if wrap {
            writer.write_record(kind::END_COND_FORMATTINGS, &[])?;
            writer.write_record(kind::FRT_END, &[])?;
        }
        let updated = splice(bytes, site..site, &encoded);

        let span = SheetLayout::scan_with_limits(&updated, limits)?
            .units_of(kind::BEGIN_COND_FORMATTING)
            .nth(at.0)
            .map(|unit| unit.span.clone())
            .ok_or_else(|| invalid("the conditional format is missing"))?;
        let at = rule_end(&updated, span, at.1, limits)?;
        let mut updated = updated;
        store_classic_lengths(&mut updated[..at], &bar, limits)?;
        let mut link = Vec::new();
        let mut writer = Encoder::new(&mut link, limits);
        writer.write_record(kind::FRT_BEGIN, &[2, 14, 0, 0])?;
        writer.write_record(kind::CF_RULE_EXT, &serialize_rule_extension_guid(guid))?;
        writer.write_record(kind::FRT_END, &[])?;
        self.staged
            .replace_worksheet(&uri, splice(&updated, at..at, &link))
    }

    /// Replace a classic format, whose lengths are those that its
    /// extension shows, whose data bars have extensions. Each
    /// extension follows the ranges and the changed settings of its rule.
    pub(super) fn set_linked(
        &mut self,
        sheet: usize,
        index: usize,
        mut format: Formatting,
    ) -> Result<bool> {
        let uri = self.staged.worksheet(sheet)?;
        let formats = self.staged.feature_pass(&uri, sheet)?.formats;
        let before = formats
            .iter()
            .filter(|format| format.record_kind == RecordKind::Classic)
            .nth(index)
            .ok_or_else(|| invalid("the conditional format is missing"))?;
        let mut links = Vec::new();
        let mut changed = false;
        for (position, rule) in format.rules.iter_mut().enumerate() {
            let Some(guid) = rule.classic_extension_guid.take() else {
                continue;
            };
            let old = before
                .rules
                .iter()
                .find(|old| old.classic_extension_guid == Some(guid))
                .and_then(|old| old.data_bar.as_ref())
                .ok_or_else(|| refuse(NO_LINK))?;
            let new = rule.data_bar.as_mut().ok_or_else(|| refuse(NO_LINK))?;
            let held = linked_bar(&formats, before, &guid)?;
            let mut bar = held.clone();
            for (new, old, bound) in [
                (&new.min_cfvo, &old.min_cfvo, &mut bar.min_cfvo),
                (&new.max_cfvo, &old.max_cfvo, &mut bar.max_cfvo),
            ] {
                if new != old {
                    changed |= bound != new;
                    bound.clone_from(new);
                }
            }
            (bar.min_length, bar.max_length) = (new.min_length, new.max_length);
            if new.show_value != old.show_value {
                bar.show_value = new.show_value;
            }
            if bar.min_length > bar.max_length || bar.max_length > 100 {
                return Err(invalid("a data bar's lengths are out of order"));
            }
            (new.min_length, new.max_length) = classic_lengths(&bar);
            changed |= (bar.min_length, bar.max_length, bar.show_value)
                != (held.min_length, held.max_length, held.show_value);
            links.push((position, bar, guid));
        }
        let mut plain = before.clone();
        for rule in &mut plain.rules {
            rule.classic_extension_guid = None;
        }
        let encoded = self.encode(sheet, Some(index), &format)?;
        if !changed && encoded == self.encode(sheet, Some(index), &plain)? {
            return Ok(false);
        }
        self.unlink_bars(sheet, before)?;
        self.splice(sheet, Some(index), encoded)?;
        for (rule, bar, guid) in links {
            self.link_bar(sheet, (index, rule), &format, bar, guid)?;
        }
        Ok(true)
    }

    /// Remove the extensions of a classic format's data bars.
    pub(super) fn unlink_bars(&mut self, sheet: usize, classic: &Formatting) -> Result<()> {
        let uri = self.staged.worksheet(sheet)?;
        let limits = self.staged.raw_limits();
        let mut bytes: Option<Vec<u8>> = None;
        for guid in classic
            .rules
            .iter()
            .filter_map(|rule| rule.classic_extension_guid)
        {
            let held = match &bytes {
                Some(bytes) => bytes,
                None => self.staged.blob(&uri)?,
            };
            let span = extension_group(held, &guid, limits)?;
            bytes = Some(splice(held, span, &[]));
        }
        if let Some(bytes) = bytes {
            self.staged.replace_worksheet(&uri, bytes)?;
        }
        Ok(())
    }
}

/// The extension of the bar that `guid` links, when it covers the same cells.
fn linked_bar<'a>(
    formats: &'a [Formatting],
    classic: &Formatting,
    guid: &[u8; 16],
) -> Result<&'a Bar14> {
    let (group, bar) = formats
        .iter()
        .flat_map(|group| group.rules.iter().map(move |rule| (group, rule)))
        .find(|(_, rule)| {
            rule.extension14
                .is_some_and(|meta| meta.guid_present && meta.guid == *guid)
        })
        .and_then(|(group, rule)| Some((group, rule.data_bar14.as_ref()?)))
        .ok_or_else(|| refuse(NO_LINK))?;
    if group.ranges != classic.ranges {
        return Err(refuse(
            "the data bar and its extension cover different ranges",
        ));
    }
    Ok(bar)
}

/// The lengths of the classic record beside `bar`. Excel stores its default
/// lengths there when the extension has the full range ([MS-XLSB] `BrtBeginDatabar14`).
fn classic_lengths(bar: &Bar14) -> (u8, u8) {
    match (bar.min_length, bar.max_length) {
        (0, 100) => (10, 90),
        lengths => lengths,
    }
}

/// Store the lengths beside `bar` in the last classic bar of `bytes`.
fn store_classic_lengths(bytes: &mut [u8], bar: &Bar14, limits: Limits) -> Result<()> {
    let mut at = None;
    let mut records = Records::new(bytes, limits);
    while let Some(record) = records.step() {
        let record = record?;
        if record.kind() == kind::BEGIN_DATABAR {
            at = Some(records.offset() - record.payload().len());
        }
    }
    if let Some(lengths) = at.and_then(|at| bytes.get_mut(at..at + 2)) {
        (lengths[0], lengths[1]) = classic_lengths(bar);
    }
    Ok(())
}

/// The extension Excel shows for a classic bar without one: red negative
/// bars and a black axis. The positive color stays with the classic rule.
fn fresh_extension(rule: &Rule) -> Result<Bar14> {
    let base = rule
        .data_bar
        .as_ref()
        .ok_or_else(|| refuse("the conditional format is not a data bar"))?;
    let mut bar = Bar14::new(base.min_cfvo.clone(), base.max_cfvo.clone(), opaque(0));
    bar.positive_color = None;
    bar.negative_color = Some(opaque(0x00FF_0000));
    bar.axis_color = Some(opaque(0));
    bar.min_length = base.min_length;
    bar.max_length = base.max_length;
    bar.show_value = base.show_value;
    Ok(bar)
}
