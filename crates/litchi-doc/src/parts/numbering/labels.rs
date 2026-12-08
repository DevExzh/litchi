//! The list labels Word displays in front of list paragraphs; see
//! [`ListLabelResolver`].

use std::collections::{HashMap, HashSet};
use std::fmt;

use super::model::{ListFollowCharacter, ListTables, NumberFormat};
use crate::leniency::{ListLabelDefect, ToleranceReport};
use crate::paragraph::Paragraph;
use crate::parts::pap::ParagraphProperties;
use crate::parts::pap_bin_table::PapBinTable;
use crate::parts::styles::StyleSheet;
use crate::parts::text::TextExtractor;

mod legacy;
mod merged_cells;

/// The number of levels a list definition can have.
const LEVELS: usize = 9;

/// `sprmPIlfo` value `0xF801`, which places a paragraph in no list
/// ([MS-DOC] 2.6.2).
const NOT_IN_LIST: i16 = -2047;

/// `sprmPIlvl` value that excludes a paragraph from list numbering.
const SKIPPED_LEVEL: u8 = 12;

/// Read_ListLevel maps levels 9–11 to the body-text level. Level 12
/// explicitly skips numbering ([MS-DOC] 2.6.2, sprmPIlvl).
fn body_text_level(level: u8) -> bool {
    (LEVELS as u8..=SKIPPED_LEVEL).contains(&level)
}

/// The largest letter-format number rendered (thirty repetitions of `Z`).
const MAX_LETTER_NUMBER: u32 = 26 * 30;

/// What a list label shows.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum ListLabelKind {
    /// A bullet level (`MSONFC` `0x17`); the label text is the bullet
    /// character.
    Bullet,
    /// A level with a number sequence.
    Numbered {
        /// The paragraph's own level number.
        number: u32,
        /// The format of that number.
        format: NumberFormat,
    },
    /// A level without a number sequence (`MSONFC` `0xFF`); the label text
    /// is the level text with the numbers of more significant levels filled
    /// in, and may be empty.
    Unnumbered,
}

/// The label Word displays in front of one list paragraph.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ListLabel {
    level: u8,
    kind: ListLabelKind,
    text: String,
    follow: ListFollowCharacter,
    own_number_suffix: Option<char>,
}

impl ListLabel {
    /// The zero-based list level of the paragraph.
    #[must_use]
    pub fn level(&self) -> u8 {
        self.level
    }

    /// What the label shows.
    #[must_use]
    pub fn kind(&self) -> ListLabelKind {
        self.kind
    }

    /// The label text, without the character that follows it.
    #[must_use]
    pub fn text(&self) -> &str {
        &self.text
    }

    /// The character Word puts between the label and the paragraph text.
    #[must_use]
    pub fn follow(&self) -> ListFollowCharacter {
        self.follow
    }

    /// The label as a plain ordered-list marker: `Some((number, suffix))`
    /// when the label is exactly the paragraph's own level number in arabic
    /// digits followed by `.` or `)`.
    #[must_use]
    pub fn arabic_marker(&self) -> Option<(u32, char)> {
        match (self.kind, self.own_number_suffix) {
            (
                ListLabelKind::Numbered {
                    number,
                    format: NumberFormat::Arabic,
                },
                Some(suffix),
            ) => Some((number, suffix)),
            _ => None,
        }
    }
}

/// Why a list paragraph's label cannot be resolved.
#[derive(Debug, Clone, PartialEq, Eq)]
#[non_exhaustive]
pub enum ListLabelError {
    /// A repair would need recording, but the paragraph has no character
    /// position to identify it in the document's tolerance report.
    MissingParagraphPosition,
    /// No readable list tables are available. When the stored tables could
    /// not be parsed, the document also reports an auxiliary-table defect.
    NoListTables,
    /// The paragraph's `iLfo` names no definition and the previous binding
    /// could not be determined from the formatting data.
    MissingDefinition {
        /// The paragraph's one-based `iLfo`, sign removed.
        list_format_override: u16,
    },
    /// The level is outside the nine supported list levels.
    MissingLevel {
        /// The paragraph's zero-based level.
        level: u8,
    },
    /// The level text of the list definition was not read.
    MissingLevelText,
    /// A placeholder in the level text names a level less significant than
    /// the paragraph's own level ([MS-DOC] 2.4.6.3, part 2, step 4).
    InvalidPlaceholder {
        /// The paragraph's zero-based level.
        level: u8,
        /// The level the placeholder names.
        placeholder: u16,
    },
    /// The number format has no rendering this resolver can reproduce.
    UnsupportedFormat {
        /// The number format.
        format: NumberFormat,
    },
    /// The number is outside the range the format can show.
    NumberOutOfRange {
        /// The number format.
        format: NumberFormat,
        /// The number.
        number: u32,
    },
    /// A spelled-out or ordinal format whose label language is not English.
    UnsupportedLanguage {
        /// The number format.
        format: NumberFormat,
        /// The language identifier, when the paragraph names one.
        language: Option<u16>,
    },
    /// The level counts from a start value outside 0 through 32767
    /// ([MS-DOC] 2.9.150 `LVLF.iStartAt`, 2.9.133 `LFOLVL.iStartAt`), for
    /// which Word and LibreOffice show different numbers.
    StartOutOfRange {
        /// The stored start value.
        start: u32,
    },
    /// A Word 6.0/95 auto-numbered paragraph whose level has no number
    /// format: neither the paragraph nor an earlier paragraph of its
    /// numbering, nor the section's outline numbering, gives a descriptor.
    MissingLegacyDescriptor,
}

impl fmt::Display for ListLabelError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::MissingParagraphPosition => formatter.write_str("the paragraph has no document position for recording its list-label repair"),
            Self::NoListTables => formatter.write_str(
                "the paragraph is in a list, but the document's list tables are missing or could not be read",
            ),
            Self::MissingDefinition {
                list_format_override,
            } => write!(
                formatter,
                "list format override {list_format_override} has no list definition"
            ),
            Self::MissingLevel { level } => write!(
                formatter,
                "list level {level} is not defined by the paragraph's list"
            ),
            Self::MissingLevelText => formatter.write_str("the list level text was not read"),
            Self::InvalidPlaceholder { level, placeholder } => write!(
                formatter,
                "the text of list level {level} refers to the less significant level {placeholder}"
            ),
            Self::UnsupportedFormat { format } => {
                write!(formatter, "list number format {format:?} is not supported")
            },
            Self::NumberOutOfRange { format, number } => write!(
                formatter,
                "list number {number} cannot be shown in format {format:?}"
            ),
            Self::StartOutOfRange { start } => write!(
                formatter,
                "the list level starts at {start}, outside 0 through 32767"
            ),
            Self::MissingLegacyDescriptor => formatter.write_str(
                "the auto-numbered paragraph has no autonumbering descriptor for its level",
            ),
            Self::UnsupportedLanguage { format, language } => match language {
                Some(language) => write!(
                    formatter,
                    "list number format {format:?} is only supported for English, not language {language:#06x}"
                ),
                None => write!(
                    formatter,
                    "list number format {format:?} is only supported for English, and the paragraph names no language"
                ),
            },
        }
    }
}

impl std::error::Error for ListLabelError {}

/// One top-level element of [`crate::Document::elements_with_list_labels`]
/// with the list label Word displays in front of it. The paragraphs of a table
/// expose their own labels through [`Paragraph::list_label`].
#[derive(Debug)]
#[non_exhaustive]
pub struct LabeledElement {
    /// The paragraph or table.
    pub element: crate::Element,
    /// `None` for a table or a paragraph that is not in a list; otherwise
    /// the paragraph's label, or why it cannot be resolved.
    pub label: Option<Result<ListLabel, ListLabelError>>,
}

/// One effective level: the definition's `LVL`, or the `LFOLVL`
/// replacement.
#[derive(Debug, Clone, Copy)]
struct LevelView<'a> {
    start_at: u32,
    format: NumberFormat,
    legal: bool,
    /// `Some(ilvlRestartLim)` when `fNoRestart` is set.
    restart_limit: Option<u8>,
    placeholders: [u8; LEVELS],
    text: &'a [u16],
    follow: ListFollowCharacter,
}

impl LevelView<'_> {
    fn has_sequence(&self) -> bool {
        !matches!(self.format, NumberFormat::Bullet | NumberFormat::None)
    }

    /// The one-based positions ReadLVL can replace in the stored XST.
    fn positions(&self) -> impl Iterator<Item = usize> + Clone + '_ {
        self.placeholders
            .iter()
            .copied()
            .take_while(|&p| p != 0)
            .map(usize::from)
            .filter(|&p| p <= self.text.len())
    }

    /// Whether a paragraph of `level` restarts this level `own`.
    fn restarts_after(&self, own: u8, level: u8) -> bool {
        level < self.restart_limit.unwrap_or(own)
    }
}

#[derive(Clone, Copy)]
struct Binding {
    lfo: usize,
    definition: usize,
    level: u8,
}

impl Binding {
    fn needs_default_level(self, tables: &ListTables) -> bool {
        tables.structures()[self.definition]
            .level(self.level)
            .is_none()
            && tables.overrides()[self.lfo]
                .level_override(self.level)
                .and_then(|entry| entry.format.as_ref())
                .is_none()
    }
}

/// The counters of one list definition within one story.
type Counters = [Option<u32>; LEVELS];

/// Resolves the labels of list paragraphs fed to it in story order.
///
/// Feed every paragraph of the document, in the order
/// [`crate::Document::paragraphs`] returns them, to
/// [`Self::resolve`]: paragraphs that are not shown (for example the
/// paragraphs of table cells) still advance the counters.
///
/// The resolver walks the paragraphs of a document in story order
/// and keeps the list counters [MS-DOC] 2.4.6.3 and 2.4.6.4 describe:
///
/// - Counters belong to a list definition (`LSTF.lsid`), not to a list
///   format override, so paragraphs that reach one definition through
///   several `LFO`s continue one sequence, also across paragraphs of other
///   lists in between.
/// - A level starts at `LVLF.iStartAt` and counts up by one for each
///   paragraph of that level.
/// - A level restarts after a paragraph of a more significant level of the
///   same list, or, when `LVLF.fNoRestart` is set, only after a paragraph of a
///   level more significant than `LVLF.ilvlRestartLim`.
/// - The first paragraph that uses an `LFO`, at whatever level, restarts
///   its own level at the override's start value when that level's
///   `LFOLVL` sets `fStartAt` (or at the
///   replacement `LVL`'s `iStartAt` when `fFormatting` is also set). A
///   replacement `LVL` without `fStartAt` keeps the definition's start
///   value.
/// - The level text `LVL.xst` holds a placeholder at each position
///   `LVLF.rgbxchNums` names. A control character at any other position
///   shows nothing (a tab shows as a space). A placeholder for the paragraph's own level
///   shows its number; one for a more significant level shows that level's
///   current number. With `LVLF.fLegal`,
///   the numbers of the more significant levels are shown in arabic digits
///   unless their format is `msonfcArabicLZ`.
/// - A paragraph counts once for each more significant level of its list
///   that has no counted paragraph since that level last restarted, as if
///   a paragraph of that level preceded it: such a level shows its start
///   value, and its next paragraph continues from there (a list that
///   begins at its second level shows `1.1`, and its next first-level
///   paragraph shows `2.`).
///   This holds whatever the paragraph's own level shows, a bullet
///   included.
/// - Hidden paragraphs and paragraphs whose text is a tracked deletion are
///   counted, as LibreOffice's text export shows them with tracked changes
///   displayed.
/// - A paragraph whose `iLvl` is 12 is skipped: it shows no label and does
///   not count. An `iLfo` of 0 or `0xF801` places a paragraph in no list.
/// - A legacy autonumbering descriptor (`sprmPAnld`) on a paragraph does not
///   number it: in a Word 97 or later document only `iLfo` and `iLvl` place
///   a paragraph in a list, as Word and LibreOffice show it.
/// - An unbound override leaves the already applied paragraph or style rule
///   in effect. An undefined level takes its override or the default decimal
///   number and period. These substitutions appear in
///   [`crate::Document::tolerance_report`].
/// - A Word 6.0/95 document has no list tables: its paragraphs are numbered
///   by their autonumbering level and descriptor
///   ([`crate::parts::pap::ParagraphProperties::legacy_numbering`] and
///   `legacy_autonumbering`) and by the section's outline numbering
///   ([`crate::section::OutlineNumbering`]). Consecutive paragraphs with
///   their own level form one numbering run, which a paragraph without one,
///   the start or end of a table, or the end of a table cell (unless the
///   descriptor numbers across cells) ends; level 12 keeps the run going
///   unnumbered. Levels 10 and 11 number and bullet the first level; levels
///   1 through 9 are outline levels formatted by the section's outline
///   numbering when it has one. A level takes its format from the first
///   paragraph of the run that uses it; in a table a run continues the
///   numbering of its column. Paragraphs numbered by their style continue
///   one document-wide sequence, or the heading numbering for outline
///   levels; a section whose outline numbering restarts restarts the
///   outline levels. A heading level that the paragraph's style gives
///   without a descriptor counts but shows no label, as LibreOffice shows
///   none; a level the paragraph gives itself without a descriptor, outside
///   a section with outline numbering, uses the run's first descriptor if one
///   follows, or the default decimal number and period.
///   A label shows the descriptor's text before and after the number; one
///   that includes previous levels starts with the label of the level
///   above it. A level without a number shows its text alone, as a bullet
///   when the text is one symbol or the paragraph is bulleted.
/// - WinWord 2 stores single-byte sequence properties. Direct levels 1
///   through 9 number the outline and 10 numbers body paragraphs. With the
///   default decimal format each shows its own number followed by a period.
///   Within a run, level 12 is an unnumbered first-level item. The first two
///   outline levels continue counting across it. Deeper levels start new sequences
///   under their new parents, following LibreOffice's `SwWW8ImplReader::NextAnlLine`
///   and `SwNumberTreeNode::ValidateHierarchical`. A Word 2 numbered run (`CHP.fNumRun`)
///   retains its stored text alongside the resolved paragraph label. A label
///   of `1.` followed by stored text `1. Typed` displays as `1. 1. Typed`,
///   as in LibreOffice. Other formats, sequence glyphs and style-only
///   numbering that do not establish a label, and unresolved Macintosh 4/5
///   sequence properties, leave the stored text visible and are reported as
///   [`crate::word6::Word2Defect::UnresolvedSequenceNumbering`].
/// - Covered cells and table row marks have no visible list paragraph and do
///   not advance the counters. The first cell of a merge counts normally.
/// - Every story (main text, footnotes, headers and footers, comments,
///   endnotes, text boxes, header text boxes) keeps its own counters.
///
/// Number formats ([MS-OSHARED] 2.2.1.3 `MSONFC`) render as Word renders
/// them for decimal, zero-padded decimal, upper and lower roman, upper and
/// lower letters, full-width decimal, the enclosed decimal forms up to 20,
/// number-in-dash, and, when the paragraph's first run is in an English
/// language, ordinal (`1st`), cardinal text (`One`) and ordinal text
/// (`First`). Any other format, or a number outside a
/// format's range, is reported as a [`ListLabelError`] instead of a guess.
pub struct ListLabelResolver<'d> {
    tables: Option<&'d ListTables>,
    stories: Vec<(u32, u32)>,
    story: Option<usize>,
    stylesheet: Option<&'d StyleSheet>,
    source_runs: Option<(&'d PapBinTable, &'d TextExtractor)>,
    pub(crate) repairs: ToleranceReport,
    covered_cells: Vec<crate::CpRange>,
    /// The index of the first definition of each `lsid`.
    definitions: HashMap<u32, usize>,
    counters: HashMap<u32, Counters>,
    /// The `LFO`s a paragraph of the current story has used.
    started: HashSet<usize>,
    /// The Word 6.0/95 auto-numbering counters, for a document older than
    /// Word 97.
    legacy: Option<legacy::Legacy<'d>>,
}

impl fmt::Debug for ListLabelResolver<'_> {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("ListLabelResolver")
            .field("stories", &self.stories)
            .field("story", &self.story)
            .field("lists", &self.counters.len())
            .finish_non_exhaustive()
    }
}

impl<'d> ListLabelResolver<'d> {
    /// A resolver over `tables`, with one counter set per story range
    /// (`[start, end)` character positions).
    pub(crate) fn new(tables: Option<&'d ListTables>, stories: Vec<(u32, u32)>) -> Self {
        Self::with_legacy(tables, stories, None)
    }

    /// A resolver over a Word 6.0/95 (or older) document's auto-numbering,
    /// whose main story has `sections`.
    pub(crate) fn legacy(
        stories: Vec<(u32, u32)>,
        sections: &'d [crate::section::Section],
    ) -> Self {
        let sections = sections
            .iter()
            .map(|section| {
                (
                    section.start_cp,
                    section.end_cp,
                    section.outline_numbering.as_ref(),
                )
            })
            .collect();
        Self::with_legacy(None, stories, Some(legacy::Legacy::new(sections)))
    }

    fn with_legacy(
        tables: Option<&'d ListTables>,
        stories: Vec<(u32, u32)>,
        legacy: Option<legacy::Legacy<'d>>,
    ) -> Self {
        let mut definitions = HashMap::new();
        for (index, structure) in tables
            .map_or(&[][..], ListTables::structures)
            .iter()
            .enumerate()
        {
            definitions.entry(structure.list_id).or_insert(index);
        }
        Self {
            tables,
            stories,
            story: None,
            stylesheet: None,
            source_runs: None,
            repairs: ToleranceReport::default(),
            covered_cells: Vec::new(),
            definitions,
            counters: HashMap::new(),
            started: HashSet::new(),
            legacy,
        }
    }

    pub(crate) fn with_document_context(
        mut self,
        text: &'d TextExtractor,
        pap: Option<&'d PapBinTable>,
        stylesheet: Option<&'d StyleSheet>,
    ) -> Self {
        self.source_runs = pap.map(|pap| (pap, text));
        self.stylesheet = stylesheet;
        self.covered_cells = merged_cells::ranges(text, pap, &self.stories);
        self
    }

    pub(crate) fn discover_later_descriptors(
        mut self,
        document: &crate::Document,
    ) -> HashMap<u32, crate::parts::pap::LegacyAutoNumbering> {
        let Some(legacy) = &mut self.legacy else {
            return HashMap::new();
        };
        legacy.start_discovery();
        for paragraph in document.paragraphs_iter().flatten() {
            let _ = self.resolve(&paragraph);
        }
        self.legacy
            .as_mut()
            .map(legacy::Legacy::finish_discovery)
            .unwrap_or_default()
    }

    pub(crate) fn use_later_descriptors(
        &mut self,
        descriptors: &'d HashMap<u32, crate::parts::pap::LegacyAutoNumbering>,
    ) {
        if let Some(legacy) = &mut self.legacy {
            legacy.later_descriptors = Some(descriptors);
        }
    }

    /// The label of `paragraph`, which must follow the paragraphs given
    /// before it in story order.
    ///
    /// Returns `Ok(None)` for a paragraph that is not in a list or that
    /// list numbering skips.
    ///
    /// # Errors
    ///
    /// Returns a [`ListLabelError`] when the numbering data is unreadable or
    /// the label has no unambiguous rendering. A repair on a paragraph
    /// without a character position returns [`ListLabelError::MissingParagraphPosition`].
    /// A paragraph whose label fails leaves the counters as they were.
    pub fn resolve(&mut self, paragraph: &Paragraph) -> Result<Option<ListLabel>, ListLabelError> {
        let covered = paragraph.cp_range().is_some_and(|range| {
            let cp = range.start();
            self.enter_story(cp);
            let index = self.covered_cells.partition_point(|r| r.end() <= cp);
            self.covered_cells
                .get(index)
                .is_some_and(|r| r.contains(cp))
        });
        if let Some(legacy) = &mut self.legacy {
            return legacy.resolve(paragraph, covered, &mut self.repairs);
        }
        let properties = paragraph.properties();
        if covered || properties.is_table_row_end || properties.inner_table_row_end {
            return Ok(None);
        }
        let Some(signed_lfo) = properties
            .list_format_override
            .filter(|value| !matches!(*value, 0 | NOT_IN_LIST))
        else {
            return Ok(None);
        };
        let level = properties.list_level.unwrap_or(0);
        if body_text_level(level) {
            if level != SKIPPED_LEVEL {
                record_repair(&mut self.repairs, paragraph, ListLabelDefect::InvalidLevel)?;
            }
            return Ok(None);
        }
        let tables = self.tables.ok_or(ListLabelError::NoListTables)?;
        let binding @ Binding {
            lfo: lfo_index,
            definition: definition_index,
            level,
        } = match self.binding(signed_lfo, level) {
            Some(binding) => binding,
            None => {
                let inherited = if signed_lfo < 0 {
                    // Read_LFOPosition explicitly cancels the previous rule.
                    None
                } else {
                    self.previous_binding(paragraph, signed_lfo)?
                };
                record_repair(
                    &mut self.repairs,
                    paragraph,
                    ListLabelDefect::MissingDefinition,
                )?;
                let Some(binding) = inherited else {
                    return Ok(None);
                };
                binding
            },
        };
        let definition = &tables.structures()[definition_index];
        if usize::from(level) >= LEVELS {
            return Err(ListLabelError::MissingLevel { level });
        }
        if binding.needs_default_level(tables) {
            record_repair(&mut self.repairs, paragraph, ListLabelDefect::MissingLevel)?;
        }
        let view = |index: u8| level_view(tables, lfo_index, definition_index, index);
        let own = view(level)?;
        // The first paragraph that uses an `LFO`, at any level, applies the
        // `LFOLVL` start value of its own level ([MS-DOC] 2.4.6.4, step 10).
        let first_use = !self.started.contains(&lfo_index);

        // The counters are worked out on a copy and kept only once the
        // label is built, so a paragraph whose label fails changes nothing.
        let mut counters = self
            .counters
            .get(&definition.list_id)
            .copied()
            .unwrap_or([None; LEVELS]);
        for (deeper, counter) in counters.iter_mut().enumerate().skip(usize::from(level) + 1) {
            if (deeper < definition.levels.len() || counter.is_some())
                && view(deeper as u8)?.restarts_after(deeper as u8, level)
            {
                *counter = None;
            }
        }

        // A paragraph counts for each more significant level that has no
        // counted paragraph since it last restarted, as if a paragraph of
        // that level preceded it.
        for upper in 0..level {
            let shown = view(upper)?;
            if counters[usize::from(upper)].is_none() && shown.has_sequence() {
                let number = next_number(&counters, false, tables, lfo_index, upper, &shown)?;
                counters[usize::from(upper)] = Some(number);
            }
        }

        let kind = if own.has_sequence() {
            let number = next_number(&counters, first_use, tables, lfo_index, level, &own)?;
            counters[usize::from(level)] = Some(number);
            ListLabelKind::Numbered {
                number,
                format: own.format,
            }
        } else if own.format == NumberFormat::Bullet {
            ListLabelKind::Bullet
        } else {
            ListLabelKind::Unnumbered
        };
        let text = match kind {
            ListLabelKind::Bullet => bullet_text(own.text),
            _ => {
                let mut text = String::new();
                let positions = own.positions();
                for (offset, unit) in decode_units(own.text) {
                    if positions.clone().any(|position| position == offset + 1) {
                        let placeholder = unit.placeholder;
                        if placeholder > u16::from(level) {
                            return Err(ListLabelError::InvalidPlaceholder { level, placeholder });
                        }
                        let index = placeholder as u8;
                        let shown = if index == level { own } else { view(index)? };
                        if !shown.has_sequence() {
                            continue;
                        }
                        let number = counters[usize::from(index)].unwrap_or(shown.start_at);
                        let format = if own.legal
                            && index != level
                            && shown.format != NumberFormat::DecimalZero
                        {
                            NumberFormat::Arabic
                        } else {
                            shown.format
                        };
                        text.push_str(&render_number(format, number, paragraph)?);
                    } else if let Some(character) = unit.character {
                        // A C0 control character outside a placeholder
                        // position shows nothing; a tab shows as a space.
                        match character {
                            '\t' => text.push(' '),
                            control if control.is_ascii_control() => {},
                            character => text.push(character),
                        }
                    }
                }
                text
            },
        };
        // Only a label that resolved counts.
        self.counters.insert(definition.list_id, counters);
        self.started.insert(lfo_index);
        let own_number_suffix = own_number_suffix(&own, level);
        Ok(Some(ListLabel {
            level,
            kind,
            text,
            follow: own.follow,
            own_number_suffix,
        }))
    }

    fn binding(&self, signed_lfo: i16, level: u8) -> Option<Binding> {
        let index = usize::from(signed_lfo.unsigned_abs()).checked_sub(1)?;
        let lfo = self.tables?.overrides().get(index)?;
        Some(Binding {
            lfo: index,
            definition: *self.definitions.get(&lfo.list_id)?,
            level,
        })
    }

    /// GetNumRuleForActivation and RegisterNumFormatOnTextNode leave the
    /// already applied rule and its level alone when activation fails.
    fn previous_binding(
        &self,
        paragraph: &Paragraph,
        missing_lfo: i16,
    ) -> Result<Option<Binding>, ListLabelError> {
        use crate::sprm::Grpprl;
        use crate::sprm_operations::{SPRM_P_ILFO, SPRM_P_ILVL};

        let unreadable = || ListLabelError::MissingDefinition {
            list_format_override: missing_lfo.unsigned_abs(),
        };
        let mut previous = None;
        let apply = |previous: &mut Option<Binding>, lfo: i16, level: u8| {
            if lfo <= 0 || body_text_level(level) {
                *previous = None;
            } else if let Some(binding) = self.binding(lfo, level) {
                *previous = Some(binding);
            }
        };

        if let Some((styles, style)) = self.stylesheet.zip(paragraph.properties().style_index) {
            let (_, pap, _) = styles
                .resolve_paragraph_style_sprms(style)
                .map_err(|_| unreadable())?;
            // RegisterNumFormatOnStyle installs a rule if activation succeeds.
            // SetTextFormatCollAndListLevel applies the style's level to that
            // rule, even when the rule itself came from a parent style.
            let mut level = 0;
            for sprm in Grpprl::parse(&pap).map_err(|_| unreadable())?.iter() {
                match sprm.opcode {
                    SPRM_P_ILVL => level = sprm.operand_byte().ok_or_else(unreadable)?,
                    SPRM_P_ILFO => apply(
                        &mut previous,
                        sprm.operand_word().ok_or_else(unreadable)? as i16,
                        0,
                    ),
                    _ => {},
                }
            }
            if body_text_level(level) {
                previous = None;
            } else if let Some(binding) = &mut previous {
                binding.level = level;
            }
        }
        if let Some(run) =
            self.source_runs
                .zip(paragraph.cp_range())
                .and_then(|((pap, text), range)| {
                    pap.paragraph_run_for_text(
                        range.start(),
                        range.end(),
                        text.text_at_range(range.start(), range.end()),
                    )
                })
        {
            let sprms = Grpprl::parse(&run.direct_grpprl).map_err(|_| unreadable())?;
            let inherited = previous;
            let mut style = run.initial_style_index;
            let mut level = 0;
            for sprm in sprms.iter() {
                if let Some(requested) =
                    ParagraphProperties::requested_style(&sprm, style).map_err(|_| unreadable())?
                {
                    // Only direct bindings after the last effective style change
                    // can override the final paragraph style.
                    style = Some(requested);
                    previous = inherited;
                    level = 0;
                }
                match sprm.opcode {
                    SPRM_P_ILVL => level = sprm.operand_byte().ok_or_else(unreadable)?,
                    SPRM_P_ILFO => {
                        apply(
                            &mut previous,
                            sprm.operand_word().ok_or_else(unreadable)? as i16,
                            level,
                        );
                        level = 0;
                    },
                    _ => {},
                }
            }
        }
        Ok(previous)
    }

    pub(crate) fn may_repair(&self, properties: &ParagraphProperties) -> bool {
        if self.legacy.is_some() {
            return matches!(properties.legacy_numbering.level, Some(1..=11))
                && properties.legacy_autonumbering.is_none()
                && properties.legacy_numbering.style_descriptor.is_none();
        }
        let Some(lfo) = properties
            .list_format_override
            .filter(|&lfo| !matches!(lfo, 0 | NOT_IN_LIST))
        else {
            return false;
        };
        let level = properties.list_level.unwrap_or(0);
        if body_text_level(level) {
            return level != SKIPPED_LEVEL;
        }
        self.tables.is_some_and(|tables| {
            self.binding(lfo, level)
                .is_none_or(|binding| binding.needs_default_level(tables))
        })
    }

    /// Reset the counters when `cp` lies in a different story.
    fn enter_story(&mut self, cp: u32) {
        let contains = |index: usize| {
            self.stories
                .get(index)
                .is_some_and(|(start, end)| (*start..*end).contains(&cp))
        };
        if self.story.is_some_and(contains) {
            return;
        }
        let story = (0..self.stories.len()).find(|index| contains(*index));
        if story.is_some() && story != self.story {
            self.story = story;
            self.counters.clear();
            self.started.clear();
            if let Some(legacy) = &mut self.legacy {
                legacy.reset();
            }
        }
    }
}

fn record_repair(
    report: &mut ToleranceReport,
    paragraph: &Paragraph,
    defect: ListLabelDefect,
) -> Result<(), ListLabelError> {
    let range = paragraph
        .cp_range()
        .ok_or(ListLabelError::MissingParagraphPosition)?;
    report.record_wide(defect, range.start());
    Ok(())
}

/// The number the next paragraph of `level` gets: the `LFOLVL` start value
/// when `first_use` and the override sets `fStartAt`, the level's start
/// value after a restart, and one more than the current number otherwise.
/// A start value above 0x7FFF is refused.
fn next_number(
    counters: &Counters,
    first_use: bool,
    tables: &ListTables,
    lfo_index: usize,
    level: u8,
    view: &LevelView<'_>,
) -> Result<u32, ListLabelError> {
    let format_override = &tables.overrides()[lfo_index];
    let restart = first_use
        && format_override
            .level_overrides
            .iter()
            .position(|item| item.level == level)
            .and_then(|position| {
                tables
                    .metadata()
                    .override_details
                    .get(lfo_index)?
                    .get(position)
            })
            .is_some_and(|detail| detail.start_at_flag);
    let start = |start: u32| {
        if start > super::validation::MAX_START_AT {
            Err(ListLabelError::StartOutOfRange { start })
        } else {
            Ok(start)
        }
    };
    match (counters[usize::from(level)], restart) {
        (_, true) => start(
            format_override
                .level_override(level)
                .and_then(|item| item.start_at)
                .unwrap_or(view.start_at),
        ),
        (None, false) => start(view.start_at),
        (Some(current), false) => Ok(current.saturating_add(1)),
    }
}

/// The effective level `level` of `LFO` `lfo_index` over definition
/// `definition_index`.
fn level_view(
    tables: &ListTables,
    lfo_index: usize,
    definition_index: usize,
    level: u8,
) -> Result<LevelView<'_>, ListLabelError> {
    let metadata = tables.metadata();
    let format_override = &tables.overrides()[lfo_index];
    if let Some(position) = format_override
        .level_overrides
        .iter()
        .position(|item| item.level == level)
        && let Some(replacement) = format_override.level_overrides[position].format.as_ref()
    {
        let formatting = metadata
            .format_override(lfo_index)
            .and_then(|item| item.levels.get(position))
            .and_then(|item| item.formatting.as_ref())
            .ok_or(ListLabelError::MissingLevelText)?;
        let detail = metadata
            .override_details
            .get(lfo_index)
            .and_then(|details| details.get(position))
            .ok_or(ListLabelError::MissingLevelText)?;
        let text = detail
            .text
            .as_deref()
            .ok_or(ListLabelError::MissingLevelText)?;
        // The replacement's start value counts only when `fStartAt` is set
        // too; otherwise the sequence keeps the definition's start value,
        // as Word and LibreOffice show it.
        let start_at = if detail.start_at_flag {
            replacement.start_at
        } else {
            tables.structures()[definition_index]
                .level(level)
                .map_or(1, |base| base.start_at)
        };
        return Ok(LevelView {
            start_at,
            format: replacement.number_format,
            legal: formatting.legal_numbering,
            restart_limit: formatting.restart_limit,
            placeholders: formatting.placeholder_positions,
            text,
            follow: formatting.follow_character,
        });
    }
    let definition = &tables.structures()[definition_index];
    let Some(base) = definition.level(level) else {
        // SwNumRule::Get supplies a decimal level starting at one when no
        // imported LVL or formatting override defines the requested level.
        const DOT: u16 = b'.' as u16;
        const DEFAULT_TEXT: [[u16; 2]; LEVELS] = [
            [0, DOT],
            [1, DOT],
            [2, DOT],
            [3, DOT],
            [4, DOT],
            [5, DOT],
            [6, DOT],
            [7, DOT],
            [8, DOT],
        ];
        return Ok(LevelView {
            start_at: 1,
            format: NumberFormat::Arabic,
            legal: false,
            restart_limit: None,
            placeholders: [1, 0, 0, 0, 0, 0, 0, 0, 0],
            text: DEFAULT_TEXT
                .get(usize::from(level))
                .ok_or(ListLabelError::MissingLevel { level })?,
            follow: ListFollowCharacter::Tab,
        });
    };
    let formatting = metadata
        .level(definition_index, level)
        .ok_or(ListLabelError::MissingLevelText)?;
    let text = metadata
        .level_texts
        .get(definition_index)
        .and_then(|levels| levels.get(usize::from(level)))
        .ok_or(ListLabelError::MissingLevelText)?;
    Ok(LevelView {
        start_at: base.start_at,
        format: base.number_format,
        legal: formatting.legal_numbering,
        restart_limit: formatting.restart_limit,
        placeholders: formatting.placeholder_positions,
        text,
        follow: formatting.follow_character,
    })
}

/// `Some(suffix)` when the level text is exactly the level's own
/// placeholder followed by `.` or `)`.
fn own_number_suffix(view: &LevelView<'_>, level: u8) -> Option<char> {
    match view.text {
        [placeholder, suffix @ (0x2E | 0x29)]
            if *placeholder == u16::from(level) && view.positions().eq([1]) =>
        {
            char::from_u32(u32::from(*suffix))
        },
        _ => None,
    }
}

/// One UTF-16 position of a level text: its raw value as a placeholder and
/// the character it stands for when it is not one.
struct Unit {
    placeholder: u16,
    character: Option<char>,
}

/// Decode `units`, keeping each zero-based UTF-16 offset so placeholder
/// positions can be matched. A lone surrogate becomes U+FFFD; the low half
/// of a pair produces no character of its own.
fn decode_units(units: &[u16]) -> impl Iterator<Item = (usize, Unit)> + '_ {
    let mut pending_high = None;
    units.iter().enumerate().map(move |(offset, &unit)| {
        let character = match unit {
            0xD800..=0xDBFF => {
                let next = units.get(offset + 1).copied();
                if next.is_some_and(|next| (0xDC00..=0xDFFF).contains(&next)) {
                    pending_high = Some(unit);
                    None
                } else {
                    Some(char::REPLACEMENT_CHARACTER)
                }
            },
            0xDC00..=0xDFFF => match pending_high.take() {
                Some(high) => char::decode_utf16([high, unit]).next().and_then(Result::ok),
                None => Some(char::REPLACEMENT_CHARACTER),
            },
            _ => char::from_u32(u32::from(unit)),
        };
        (
            offset,
            Unit {
                placeholder: unit,
                character,
            },
        )
    })
}

/// The bullet character of a bullet level ([MS-DOC] 2.4.6.3, part 2,
/// step 3): a symbol-font private-use code point (`U+F000..=U+F0FF`) shows
/// as `U+0000..=U+00FF`; every other character shows as itself. A level
/// text of more than one character shows its first one, as LibreOffice
/// shows it; an empty text or a control character shows nothing.
fn bullet_text(units: &[u16]) -> String {
    units
        .first()
        .map(|&unit| {
            if (0xF000..=0xF0FF).contains(&unit) {
                unit & 0x00FF
            } else {
                unit
            }
        })
        .and_then(|unit| char::from_u32(u32::from(unit)))
        .filter(|character| !character.is_control())
        .map(String::from)
        .unwrap_or_default()
}

/// `number` in `format`, as Word renders it.
fn render_number(
    format: NumberFormat,
    number: u32,
    paragraph: &Paragraph,
) -> Result<String, ListLabelError> {
    let out_of_range = || ListLabelError::NumberOutOfRange { format, number };
    Ok(match format {
        NumberFormat::Arabic => number.to_string(),
        NumberFormat::DecimalZero => format!("{number:02}"),
        NumberFormat::UpperRoman => roman(number).ok_or_else(out_of_range)?,
        NumberFormat::LowerRoman => roman(number).ok_or_else(out_of_range)?.to_ascii_lowercase(),
        NumberFormat::UpperLetter => letters(number, b'A').ok_or_else(out_of_range)?,
        NumberFormat::LowerLetter => letters(number, b'a').ok_or_else(out_of_range)?,
        NumberFormat::DecimalFullWidth => number
            .to_string()
            .chars()
            .map(|digit| char::from_u32(u32::from(digit) - 0x30 + 0xFF10).unwrap_or(digit))
            .collect(),
        NumberFormat::DecimalEnclosedCircle => enclosed(number, 0x2460).ok_or_else(out_of_range)?,
        NumberFormat::DecimalEnclosedFullstop => {
            enclosed(number, 0x2488).ok_or_else(out_of_range)?
        },
        NumberFormat::DecimalEnclosedParen => enclosed(number, 0x2474).ok_or_else(out_of_range)?,
        NumberFormat::NumberInDash => format!("- {number} -"),
        NumberFormat::Ordinal | NumberFormat::CardinalText | NumberFormat::OrdinalText => {
            let language = label_language(paragraph);
            if language.is_none_or(|language| language & 0x03FF != 0x09) {
                return Err(ListLabelError::UnsupportedLanguage { format, language });
            }
            match format {
                NumberFormat::Ordinal => format!("{number}{}", ordinal_suffix(number)),
                NumberFormat::CardinalText => {
                    capitalized(english_cardinal(number).ok_or_else(out_of_range)?)
                },
                _ => capitalized(english_ordinal(number).ok_or_else(out_of_range)?),
            }
        },
        _ => return Err(ListLabelError::UnsupportedFormat { format }),
    })
}

/// The language of the paragraph's first run, which carries the label's
/// character formatting.
fn label_language(paragraph: &Paragraph) -> Option<u16> {
    paragraph
        .runs()
        .ok()?
        .first()
        .and_then(|run| run.properties().language_id)
}

/// Upper-case roman numerals for 1..=3999.
fn roman(number: u32) -> Option<String> {
    const TABLE: [(u32, &str); 13] = [
        (1000, "M"),
        (900, "CM"),
        (500, "D"),
        (400, "CD"),
        (100, "C"),
        (90, "XC"),
        (50, "L"),
        (40, "XL"),
        (10, "X"),
        (9, "IX"),
        (5, "V"),
        (4, "IV"),
        (1, "I"),
    ];
    if !(1..=3999).contains(&number) {
        return None;
    }
    let mut rest = number;
    let mut text = String::new();
    for (value, symbol) in TABLE {
        while rest >= value {
            text.push_str(symbol);
            rest -= value;
        }
    }
    Some(text)
}

/// Word's letter numbering: `A`..`Z`, then `AA`..`ZZ`, `AAA`, and so on.
fn letters(number: u32, first: u8) -> Option<String> {
    if !(1..=MAX_LETTER_NUMBER).contains(&number) {
        return None;
    }
    let letter = char::from(first + ((number - 1) % 26) as u8);
    let count = (number - 1) / 26 + 1;
    Some(std::iter::repeat_n(letter, count as usize).collect())
}

/// The enclosed form of 1..=20 starting at code point `base`.
fn enclosed(number: u32, base: u32) -> Option<String> {
    if !(1..=20).contains(&number) {
        return None;
    }
    char::from_u32(base + number - 1).map(String::from)
}

fn ordinal_suffix(number: u32) -> &'static str {
    match (number % 10, number % 100) {
        (_, 11..=13) => "th",
        (1, _) => "st",
        (2, _) => "nd",
        (3, _) => "rd",
        _ => "th",
    }
}

const ONES: [&str; 20] = [
    "zero",
    "one",
    "two",
    "three",
    "four",
    "five",
    "six",
    "seven",
    "eight",
    "nine",
    "ten",
    "eleven",
    "twelve",
    "thirteen",
    "fourteen",
    "fifteen",
    "sixteen",
    "seventeen",
    "eighteen",
    "nineteen",
];
const TENS: [&str; 10] = [
    "", "", "twenty", "thirty", "forty", "fifty", "sixty", "seventy", "eighty", "ninety",
];

/// English cardinal words for 0..=999,999.
fn english_cardinal(number: u32) -> Option<String> {
    fn below_thousand(number: u32) -> String {
        let hundreds = number / 100;
        let rest = number % 100;
        let mut text = String::new();
        if hundreds > 0 {
            text.push_str(ONES[hundreds as usize]);
            text.push_str(" hundred");
            if rest > 0 {
                text.push(' ');
            }
        }
        if rest > 0 || hundreds == 0 {
            if rest < 20 {
                text.push_str(ONES[rest as usize]);
            } else {
                text.push_str(TENS[(rest / 10) as usize]);
                if rest % 10 > 0 {
                    text.push('-');
                    text.push_str(ONES[(rest % 10) as usize]);
                }
            }
        }
        text
    }
    if number >= 1_000_000 {
        return None;
    }
    let thousands = number / 1000;
    let rest = number % 1000;
    let mut text = String::new();
    if thousands > 0 {
        text.push_str(&below_thousand(thousands));
        text.push_str(" thousand");
        if rest > 0 {
            text.push(' ');
            text.push_str(&below_thousand(rest));
        }
    } else {
        text = below_thousand(rest);
    }
    Some(text)
}

/// English ordinal words for 1..=999,999.
fn english_ordinal(number: u32) -> Option<String> {
    if number == 0 {
        return None;
    }
    let cardinal = english_cardinal(number)?;
    let split = cardinal.rfind([' ', '-']).map_or(0, |index| index + 1);
    let (head, last) = cardinal.split_at(split);
    let ordinal = match last {
        "one" => "first".to_owned(),
        "two" => "second".to_owned(),
        "three" => "third".to_owned(),
        "five" => "fifth".to_owned(),
        "eight" => "eighth".to_owned(),
        "nine" => "ninth".to_owned(),
        "twelve" => "twelfth".to_owned(),
        word if word.ends_with('y') => format!("{}ieth", &word[..word.len() - 1]),
        word => format!("{word}th"),
    };
    Some(format!("{head}{ordinal}"))
}

fn capitalized(text: String) -> String {
    let mut characters = text.chars();
    match characters.next() {
        Some(first) => first.to_uppercase().chain(characters).collect(),
        None => text,
    }
}

#[cfg(test)]
mod tests;
