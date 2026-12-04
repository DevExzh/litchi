//! The labels of Word 6.0/95 auto-numbered paragraphs; see
//! [`super::ListLabelResolver`].

use super::{LEVELS, ListLabel, ListLabelError, ListLabelKind, render_number};
use crate::leniency::{ListLabelDefect, ToleranceReport};
use crate::paragraph::Paragraph;
use crate::parts::numbering::{ListFollowCharacter, NumberFormat};
use crate::parts::pap::{LegacyAutoNumbering, ParagraphProperties};
use crate::section::OutlineNumbering;
use std::collections::HashMap;

/// `nLvlAnm` 12: the numbering skips the paragraph.
const SKIPPED: u8 = 12;

/// The kind of numbering an `nLvlAnm` value selects.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Kind {
    /// 1 through 9: outline (heading) numbering.
    Outline,
    /// 10: a numbered paragraph.
    Numbered,
    /// 11: a bulleted paragraph.
    Bulleted,
}

impl Kind {
    fn of(level: u8) -> Option<Self> {
        match level {
            1..=9 => Some(Self::Outline),
            10 => Some(Self::Numbered),
            11 => Some(Self::Bulleted),
            _ => None,
        }
    }
}

/// One numbering sequence: the counters of its nine levels and the format
/// each level took from the first paragraph that used it.
#[derive(Debug, Clone, Default)]
struct Rule {
    counters: [Option<u32>; LEVELS],
    formats: [Option<LegacyAutoNumbering>; LEVELS],
}

impl Rule {
    /// Count a paragraph of `level`, which restarts the deeper levels.
    /// A more significant level that has no counted paragraph counts as if
    /// one preceded it.
    fn count(&mut self, level: usize) -> u32 {
        for upper in 0..level {
            if self.counters[upper].is_none() {
                self.counters[upper] = Some(self.start(upper));
            }
        }
        let number = match self.counters[level] {
            Some(current) => current.saturating_add(1),
            None => self.start(level),
        };
        self.counters[level] = Some(number);
        self.counters[level + 1..].fill(None);
        number
    }

    fn start(&self, level: usize) -> u32 {
        self.formats[level]
            .as_ref()
            .map_or(1, |format| u32::from(format.start_at))
    }

    /// Give `level` the format `format` unless an earlier paragraph did.
    fn define(&mut self, level: usize, format: Option<&LegacyAutoNumbering>) {
        if self.formats[level].is_none() {
            self.formats[level] = format.cloned();
        }
    }
}

/// The numbering run a sequence of directly auto-numbered paragraphs forms.
#[derive(Debug, Clone, Copy)]
struct Area {
    kind: Kind,
    rule: usize,
}

/// The counters of Word 6.0/95 auto-numbering within one story.
///
/// Word 6.0/95 numbers a paragraph through its autonumbering level
/// (`nLvlAnm`) and descriptor (`ANLD`), and a section's outline levels
/// through the section's `OLST`. This follows the way LibreOffice's Word 6
/// reader maps them onto lists:
///
/// - Consecutive paragraphs that carry their own level form one numbering
///   run. A paragraph without one, the start or end of a table, and, unless
///   the descriptor numbers across cells (`fNumberAcross`), the end of a
///   table cell end the run; the next run starts its levels again. In a
///   table, a run that does not number across cells continues the
///   numbering of its column. A change between bullets or numbers and outline levels ends the run
///   too, except that outline numbering resumes after a run of numbered
///   paragraphs and the other way round.
/// - Level 12 keeps the run going without numbering its paragraph.
/// - Levels 10 and 11 number the first level; levels 1 through 9 number
///   the outline levels, formatted by the section's `OLST` when it has one,
///   or else by the paragraph's own descriptor.
/// - A level of a run takes its format from the first paragraph that uses
///   it.
/// - A paragraph whose style, not the paragraph itself, gives level 10 or
///   11 and a descriptor continues one document-wide sequence shared by all
///   such styles; one whose style gives an outline level continues the
///   document's heading numbering. A run that starts in a paragraph of such
///   a numbered style continues the style's sequence.
/// - A section whose `OLST` sets `fRestartHdr` restarts the outline
///   numbering, as Word does.
#[derive(Debug, Clone, Default)]
pub(super) struct Legacy<'d> {
    /// The main story's sections: their start and end and their `OLST`.
    sections: Vec<(u32, u32, Option<&'d OutlineNumbering>)>,
    section: Option<usize>,
    /// The `OLST` of the current section.
    outline: Option<&'d OutlineNumbering>,
    rules: Vec<Rule>,
    area: Option<Area>,
    /// The rule a numbered run continues.
    numbered_rule: Option<usize>,
    /// The rule an outline or bulleted run continues.
    outline_rule: Option<usize>,
    /// The sequence of the paragraphs whose style numbers them.
    style_rule: Option<usize>,
    /// The heading numbering of the paragraphs whose style gives them an
    /// outline level.
    heading_rule: Option<usize>,
    /// The current run numbers across table cells.
    across: bool,
    in_table: bool,
    after_cell: bool,
    /// The zero-based table column of the next paragraph.
    column: usize,
    /// The rule each column of the current table numbers down.
    column_rules: Vec<Option<usize>>,
    /// First descriptorless item per rule/level during the discovery pass.
    /// A later descriptor applies to the whole run, including that item.
    discovery: Option<DescriptorDiscovery>,
    pub(super) later_descriptors: Option<&'d HashMap<u32, LegacyAutoNumbering>>,
    /// The rules the current paragraph changed, as they were before.
    touched: Vec<(usize, Rule)>,
}

#[derive(Debug, Clone, Default)]
struct DescriptorDiscovery {
    first_missing: HashMap<(usize, usize), u32>,
    found: HashMap<u32, LegacyAutoNumbering>,
}

impl DescriptorDiscovery {
    fn finish_story(&mut self, rules: &[Rule]) {
        for ((rule, level), cp) in self.first_missing.drain() {
            if let Some(format) = &rules[rule].formats[level] {
                self.found.insert(cp, format.clone());
            }
        }
    }
}

/// The run state before a paragraph is numbered.
#[derive(Debug)]
struct Saved {
    area: Option<Area>,
    numbered_rule: Option<usize>,
    outline_rule: Option<usize>,
    style_rule: Option<usize>,
    heading_rule: Option<usize>,
    across: bool,
    column_rules: Vec<Option<usize>>,
    rules: usize,
}

impl<'d> Legacy<'d> {
    /// Counters over a main story of `sections`: each section's start and
    /// end and its outline numbering.
    pub(super) fn new(sections: Vec<(u32, u32, Option<&'d OutlineNumbering>)>) -> Self {
        Self {
            sections,
            ..Self::default()
        }
    }

    pub(super) fn start_discovery(&mut self) {
        self.discovery = Some(DescriptorDiscovery::default());
    }

    pub(super) fn finish_discovery(&mut self) -> HashMap<u32, LegacyAutoNumbering> {
        let Some(mut discovery) = self.discovery.take() else {
            return HashMap::new();
        };
        discovery.finish_story(&self.rules);
        discovery.found
    }

    /// Forget every counter, as a new story starts.
    pub(super) fn reset(&mut self) {
        let mut discovery = self.discovery.take();
        if let Some(discovery) = &mut discovery {
            discovery.finish_story(&self.rules);
        }
        *self = Self {
            sections: std::mem::take(&mut self.sections),
            later_descriptors: self.later_descriptors,
            discovery,
            ..Self::default()
        };
    }

    pub(super) fn resolve(
        &mut self,
        paragraph: &Paragraph,
        covered: bool,
        repairs: &mut ToleranceReport,
    ) -> Result<Option<ListLabel>, ListLabelError> {
        let properties = paragraph.properties();
        if let Some(range) = paragraph.cp_range() {
            self.enter_section(range.start());
        }
        if properties.is_table_row_end || properties.inner_table_row_end {
            self.column = 0;
            // The next row resumes its first column unless numbering runs across cells.
            self.after_cell = true;
            return Ok(None);
        }
        let in_table = properties.table_depth() > 0;
        if self.area.is_some()
            && (in_table != self.in_table || (self.after_cell && in_table && !self.across))
        {
            self.stop(None);
        }
        if in_table && !self.in_table {
            self.column = 0;
            self.column_rules.clear();
        }
        self.in_table = in_table;
        self.after_cell = properties.is_table_cell_end;
        let label = if covered {
            Ok(None)
        } else {
            self.number(paragraph, properties, repairs)
        };
        if properties.is_table_cell_end {
            self.column += 1;
        }
        label
    }

    fn number(
        &mut self,
        paragraph: &Paragraph,
        properties: &ParagraphProperties,
        repairs: &mut ToleranceReport,
    ) -> Result<Option<ListLabel>, ListLabelError> {
        let numbering = &properties.legacy_numbering;
        let own = numbering.word2_sequence_number.or(numbering.level);
        if let Some(area) = self.area {
            match own {
                Some(SKIPPED) => {
                    if numbering.word2_sequence_number.is_some() {
                        // LibreOffice's NextAnlLine inserts an uncounted top-level
                        // item. ValidateHierarchical continues its children's
                        // sequence from the preceding item's last child.
                        // Grandchildren and deeper descendants have new parents.
                        self.rules[area.rule].counters[2..].fill(None);
                    }
                },
                Some(level) if Kind::of(level) == Some(area.kind) => {},
                Some(level) => self.stop(Kind::of(level)),
                None => self.stop(None),
            }
        }
        // A paragraph whose label fails leaves the runs and their counters
        // as they were.
        let saved = Saved {
            area: self.area,
            numbered_rule: self.numbered_rule,
            outline_rule: self.outline_rule,
            style_rule: self.style_rule,
            heading_rule: self.heading_rule,
            across: self.across,
            column_rules: self.column_rules.clone(),
            rules: self.rules.len(),
        };
        self.touched.clear();
        let label = match own {
            Some(level) => match Kind::of(level) {
                Some(kind) => self.number_own(paragraph, properties, kind, level, repairs),
                None => Ok(None),
            },
            None => self.number_by_style(paragraph, properties),
        };
        if label.is_err() {
            self.area = saved.area;
            self.numbered_rule = saved.numbered_rule;
            self.outline_rule = saved.outline_rule;
            self.style_rule = saved.style_rule;
            self.heading_rule = saved.heading_rule;
            self.across = saved.across;
            self.column_rules = saved.column_rules;
            for (index, rule) in std::mem::take(&mut self.touched) {
                self.rules[index] = rule;
            }
            self.rules.truncate(saved.rules);
        }
        label
    }

    /// The rule at `index`, remembered as it was before this paragraph
    /// first changed it.
    fn rule_mut(&mut self, index: usize) -> &mut Rule {
        if !self.touched.iter().any(|(touched, _)| *touched == index) {
            self.touched.push((index, self.rules[index].clone()));
        }
        &mut self.rules[index]
    }

    fn enter_section(&mut self, cp: u32) {
        let contains = |index: usize, sections: &[(u32, u32, Option<&OutlineNumbering>)]| {
            sections
                .get(index)
                .is_some_and(|(start, end, _)| (*start..*end).contains(&cp))
        };
        // Paragraphs come in order, so the paragraph is usually in the
        // current section or the next one.
        if self
            .section
            .is_some_and(|index| contains(index, &self.sections))
        {
            return;
        }
        let next = self.section.map_or(0, |index| index + 1);
        let Some(index) = (if contains(next, &self.sections) {
            Some(next)
        } else {
            Some(self.sections.partition_point(|(_, end, _)| *end <= cp))
                .filter(|index| contains(*index, &self.sections))
        }) else {
            return;
        };
        self.section = Some(index);
        self.outline = self.sections[index].2;
        if let Some(outline) = self.outline {
            if outline.restart_each_section {
                for rule in [self.outline_rule, self.heading_rule].into_iter().flatten() {
                    self.rules[rule].counters = [None; LEVELS];
                }
            }
        }
    }

    /// End the current run; `next` is the kind of the run that follows.
    fn stop(&mut self, next: Option<Kind>) {
        let keeps_outline = matches!(
            (self.area.map(|area| area.kind), next),
            (Some(Kind::Outline), Some(Kind::Numbered))
                | (Some(Kind::Numbered), Some(Kind::Outline))
        );
        self.numbered_rule = None;
        if !keeps_outline {
            self.outline_rule = None;
        }
        self.area = None;
    }

    fn new_rule(&mut self) -> usize {
        self.rules.push(Rule::default());
        self.rules.len() - 1
    }

    /// The sequence of the paragraphs whose style numbers them, when the
    /// paragraph's style is one of them.
    fn style_sequence(&mut self, properties: &ParagraphProperties) -> Option<usize> {
        let numbering = &properties.legacy_numbering;
        if !matches!(numbering.style_level, Some(10 | 11)) || numbering.style_descriptor.is_none() {
            return None;
        }
        let rule = match self.style_rule {
            Some(rule) => rule,
            None => {
                let rule = self.new_rule();
                self.style_rule = Some(rule);
                rule
            },
        };
        self.rule_mut(rule)
            .define(0, numbering.style_descriptor.as_ref());
        Some(rule)
    }

    fn number_own(
        &mut self,
        paragraph: &Paragraph,
        properties: &ParagraphProperties,
        kind: Kind,
        level: u8,
        repairs: &mut ToleranceReport,
    ) -> Result<Option<ListLabel>, ListLabelError> {
        let area = match self.area {
            Some(area) => area,
            None => {
                let slot = match kind {
                    Kind::Numbered => self.numbered_rule,
                    Kind::Outline | Kind::Bulleted => self.outline_rule,
                };
                let across = properties
                    .legacy_autonumbering
                    .as_ref()
                    .is_some_and(|descriptor| descriptor.number_across_cells);
                // In a table, a run continues the numbering of its column
                // unless it numbers across the cells of rows.
                let column = (self.in_table && !across).then_some(self.column);
                let column_rule =
                    column.and_then(|column| self.column_rules.get(column).copied().flatten());
                let rule = match column_rule
                    .or(slot)
                    .or_else(|| self.style_sequence(properties))
                {
                    Some(rule) => rule,
                    None => self.new_rule(),
                };
                if let Some(column) = column {
                    if self.column_rules.len() <= column {
                        self.column_rules.resize(column + 1, None);
                    }
                    self.column_rules[column] = Some(rule);
                }
                match kind {
                    Kind::Numbered => self.numbered_rule = Some(rule),
                    Kind::Outline | Kind::Bulleted => self.outline_rule = Some(rule),
                }
                self.across = across;
                let area = Area { kind, rule };
                self.area = Some(area);
                area
            },
        };
        let index = match kind {
            Kind::Outline => usize::from(level - 1),
            Kind::Numbered | Kind::Bulleted => 0,
        };
        // A paragraph without its own descriptor takes its style's, as its
        // paragraph properties would.
        let own = properties
            .legacy_autonumbering
            .as_ref()
            .or(properties.legacy_numbering.style_descriptor.as_ref());
        let outline = self.outline;
        let rule = self.rule_mut(area.rule);
        match (kind, outline) {
            (Kind::Outline, Some(outline)) => {
                for upper in 0..=index {
                    rule.define(upper, Some(&outline.levels[upper]));
                }
            },
            _ if let Some(sequence) = properties.legacy_numbering.word2_sequence_number => {
                if sequence == 11
                    || properties
                        .legacy_numbering
                        .word2_sequence_format
                        .unwrap_or(0)
                        != 0
                {
                    // The sequence position is known even when its glyph is not.
                    rule.count(index);
                    return Ok(None);
                }
                rule.formats[index].get_or_insert_with(|| LegacyAutoNumbering {
                    hanging_indent: true,
                    suffix: ".".to_owned(),
                    ..LegacyAutoNumbering::default()
                });
            },
            _ => rule.define(index, own),
        }
        let cp = paragraph.cp_range().map(|r| r.start());
        let rule = &mut self.rules[area.rule];
        if rule.formats[index].is_none() {
            // NextAnlLine leaves the format unset. A later descriptor defines
            // the whole rule; SwNumRule::Get supplies the default otherwise.
            super::record_repair(repairs, paragraph, ListLabelDefect::MissingLegacyDescriptor)?;
            if let Some(format) = cp.and_then(|cp| self.later_descriptors?.get(&cp)) {
                rule.define(index, Some(format));
                return label(paragraph, rule, index, kind);
            }
            let number = rule.count(index);
            // Publish the first missing position only after this item has
            // successfully counted. A failed item cannot leave a discovery
            // entry referring to a rule that will be rolled back.
            if let (Some(discovery), Some(cp)) = (&mut self.discovery, cp) {
                discovery
                    .first_missing
                    .entry((area.rule, index))
                    .or_insert(cp);
            }
            return Ok(Some(ListLabel {
                level: index as u8,
                kind: ListLabelKind::Numbered {
                    number,
                    format: NumberFormat::Arabic,
                },
                text: format!("{number}."),
                follow: ListFollowCharacter::Tab,
                own_number_suffix: Some('.'),
            }));
        }
        label(paragraph, rule, index, kind)
    }

    fn number_by_style(
        &mut self,
        paragraph: &Paragraph,
        properties: &ParagraphProperties,
    ) -> Result<Option<ListLabel>, ListLabelError> {
        let numbering = &properties.legacy_numbering;
        match numbering.style_level {
            Some(level @ 1..=9) => {
                let rule = match self.heading_rule {
                    Some(rule) => rule,
                    None => {
                        let rule = self.new_rule();
                        self.heading_rule = Some(rule);
                        rule
                    },
                };
                let index = usize::from(level - 1);
                let rule = self.rule_mut(rule);
                let Some(descriptor) = numbering.style_descriptor.as_ref() else {
                    // A heading level without a descriptor still counts, so
                    // the levels below it number on from it, and shows no
                    // label.
                    rule.count(index);
                    return Ok(None);
                };
                rule.define(index, Some(descriptor));
                label(paragraph, rule, index, Kind::Outline)
            },
            Some(10 | 11) => match self.style_sequence(properties) {
                Some(rule) => {
                    // The shared sequence shows each style's own format.
                    self.rule_mut(rule).formats[0] = numbering.style_descriptor.clone();
                    let kind = if numbering.style_level == Some(11) {
                        Kind::Bulleted
                    } else {
                        Kind::Numbered
                    };
                    label(paragraph, self.rule_mut(rule), 0, kind)
                },
                None => Ok(None),
            },
            _ => Ok(None),
        }
    }
}

/// Count `paragraph` at `level` of `rule` and build its label.
fn label(
    paragraph: &Paragraph,
    rule: &mut Rule,
    level: usize,
    kind: Kind,
) -> Result<Option<ListLabel>, ListLabelError> {
    let Some(format) = rule.formats[level].clone() else {
        return Err(ListLabelError::MissingLegacyDescriptor);
    };
    let level_u8 = level as u8;
    let follow = if format.hanging_indent {
        ListFollowCharacter::Tab
    } else {
        ListFollowCharacter::Space
    };
    if !has_number(format.number_format) {
        // A level without a number shows its text alone: a bullet when the
        // text is one character that is not a letter or digit.
        let text = format!("{}{}", shown(&format.prefix), shown(&format.suffix));
        let units: Vec<u16> = text.encode_utf16().collect();
        let mut characters = text.chars();
        let single = matches!(
            (characters.next(), characters.next()),
            (Some(character), None) if !character.is_alphanumeric() && !character.is_control()
        );
        let (kind, text) = if single || (kind == Kind::Bulleted && units.len() == 1) {
            (ListLabelKind::Bullet, super::bullet_text(&units))
        } else {
            (ListLabelKind::Unnumbered, text)
        };
        return Ok(Some(ListLabel {
            level: level_u8,
            kind,
            text,
            follow,
            own_number_suffix: None,
        }));
    }
    let number = rule.count(level);
    let prefix = shown(&format.prefix);
    let suffix = shown(&format.suffix);
    let mut text = if format.include_previous_levels && level > 0 {
        shown_level(paragraph, rule, level - 1)?
    } else {
        String::new()
    };
    text.push_str(&prefix);
    text.push_str(&render_number(format.number_format, number, paragraph)?);
    text.push_str(&suffix);
    let plain = prefix.is_empty()
        && (level == 0 || !format.include_previous_levels)
        && format.number_format == NumberFormat::Arabic;
    let own_number_suffix = match suffix.trim_end() {
        "." if plain => Some('.'),
        ")" if plain => Some(')'),
        _ => None,
    };
    Ok(Some(ListLabel {
        level: level_u8,
        kind: ListLabelKind::Numbered {
            number,
            format: format.number_format,
        },
        text,
        follow,
        own_number_suffix,
    }))
}

/// The label `level` of `rule` shows for its current number, as the start
/// of a less significant level's label that includes previous levels: the
/// label of the level before it when this level includes previous levels
/// too, then this level's text before, number and text after. A level
/// without a format shows its number in arabic digits.
fn shown_level(paragraph: &Paragraph, rule: &Rule, level: usize) -> Result<String, ListLabelError> {
    let number = rule.counters[level].unwrap_or_else(|| rule.start(level));
    let Some(format) = rule.formats[level].as_ref() else {
        return Ok(number.to_string());
    };
    let mut text = if format.include_previous_levels && level > 0 {
        shown_level(paragraph, rule, level - 1)?
    } else {
        String::new()
    };
    text.push_str(&shown(&format.prefix));
    if has_number(format.number_format) {
        text.push_str(&render_number(format.number_format, number, paragraph)?);
    }
    text.push_str(&shown(&format.suffix));
    Ok(text)
}

/// Whether a descriptor's level shows a number. Word 6.0/95 writes 0xFF
/// for a level without one; the Word 97 bullet format (23), which no Word
/// 6.0/95 file in the corpus uses, reads the same way.
fn has_number(format: NumberFormat) -> bool {
    !matches!(format, NumberFormat::None | NumberFormat::Bullet)
}

/// The text of a descriptor as Word shows it: a control character shows
/// nothing and a tab shows as a space.
fn shown(text: &str) -> String {
    text.chars()
        .filter_map(|character| match character {
            '\t' => Some(' '),
            control if control.is_control() => None,
            character => Some(character),
        })
        .collect()
}

#[cfg(test)]
mod tests;
