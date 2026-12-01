//! Lowering a Word for MS-DOS document into the Word 97 representation the
//! document model reads.
//!
//! The lowered `WordDocument` starts with a Word 97 FIB, followed by one
//! Unicode piece of text: the main text, the footnote story and the header
//! story, in that order. Word for MS-DOS ends a paragraph with CR LF, which
//! becomes one paragraph mark; a division mark ends its section, whose last
//! paragraph ends with a paragraph mark, as the paragraph splitter of the
//! document model and the litchi DOC writer expect (a section-mark
//! character would join the paragraphs on both sides); its running-head
//! paragraphs move into the header story of their division;
//! and its footnote text, which follows the main text, becomes the footnote
//! story. The lowered formatted disk pages and section properties follow
//! the text, and every other table goes to the lowered table stream. These
//! streams exist only inside the document model; the package keeps and
//! publishes the original bytes.

use std::collections::HashMap;

use super::codepage::CodePage;
use super::header::{Header, PAGE};
use super::pages::{self, Run};
use super::properties::{Character, Division, Paragraph, Tab, Unread, running_head};
use super::tables::{self, Footnote, Summary};
use super::{Defect, Omission, Version};
use crate::leniency::ToleranceReport;
use crate::package::{Error, Result, SourceLimitKind, SourceLimits};
use crate::writer::fkp::{ChpxFkpBuilder, PapxFkpBuilder};
use crate::writer::font_table::FontTableBuilder;

/// The lowered FIB: `FibBase`, `FibRgW97`, `FibRgLw97`, the 93
/// `FibRgFcLcb97` pairs and a zero `cswNew` ([MS-DOC] 2.5.1).
const FIB_LEN: usize = 900;
/// Where the UTF-16 text starts in the lowered `WordDocument`.
const TEXT_BASE: usize = 1024;
/// `FibRgFcLcb97` has 93 pairs ([MS-DOC] 2.5.6).
const WORD97_PAIRS: usize = 93;
/// A Word 97 formatted disk page.
const WORD97_PAGE: usize = 512;
/// The budget charge of one lowered run beyond its SPRMs: the run, its
/// formatted-disk-page entry and the reader's run.
const RUN_COST: usize = 96;
/// The budget charge of one text byte: its UTF-16 code unit in the story,
/// in the lowered stream, and the reader's decoded UTF-16 and UTF-8 text.
const TEXT_COST: usize = 10;

/// Indexes of the Word 97 `FibRgFcLcb97` pairs the lowering fills.
mod pointer {
    pub(super) const STSHF: usize = 1;
    pub(super) const PLCFFND_REF: usize = 2;
    pub(super) const PLCFFND_TXT: usize = 3;
    pub(super) const PLCFSED: usize = 6;
    pub(super) const PLCFHDD: usize = 11;
    pub(super) const PLCFBTE_CHPX: usize = 12;
    pub(super) const PLCFBTE_PAPX: usize = 13;
    pub(super) const STTBF_FFN: usize = 15;
    pub(super) const PLCFFLD_MOM: usize = 16;
    pub(super) const PLCFFLD_HDR: usize = 17;
    pub(super) const PLCFFLD_FTN: usize = 18;
    pub(super) const DOP: usize = 31;
    pub(super) const CLX: usize = 33;
}

/// Word 97 text characters ([MS-DOC] 2.4.3).
mod character {
    pub(super) const FOOTNOTE: u16 = 0x0002;
    pub(super) const TAB: u16 = 0x0009;
    pub(super) const LINE_BREAK: u16 = 0x000B;
    pub(super) const PAGE_BREAK: u16 = 0x000C;
    pub(super) const PARAGRAPH_MARK: u16 = 0x000D;
    pub(super) const FIELD_BEGIN: u8 = 0x13;
    pub(super) const FIELD_END: u8 = 0x15;
    pub(super) const OPTIONAL_HYPHEN: u16 = 0x001F;
}

/// The Word for MS-DOS text bytes with a meaning of their own.
mod dos {
    pub(super) const PAGE_NUMBER: u8 = 0x01;
    pub(super) const FOOTNOTE: u8 = 0x05;
    pub(super) const TAB: u8 = 0x09;
    pub(super) const LINE_FEED: u8 = 0x0A;
    pub(super) const NEW_LINE: u8 = 0x0B;
    pub(super) const DIVISION: u8 = 0x0C;
    pub(super) const CARRIAGE_RETURN: u8 = 0x0D;
    pub(super) const OPTIONAL_HYPHEN: u8 = 0x1F;
}

/// [MS-DOC] 2.9.91 `flt` of a `PAGE` field.
const FIELD_PAGE: u8 = 33;

/// The repairs and omissions found while lowering.
#[derive(Debug, Default)]
pub(super) struct Report {
    pub(super) tolerance: ToleranceReport,
    omissions: Vec<Omission>,
}

impl Report {
    /// Record one repair at file offset `context`.
    pub(super) fn record(&mut self, defect: Defect, context: u32) {
        self.tolerance
            .record_wide(crate::leniency::Defect::Write(defect), context);
    }

    /// Record an omitted formatting kind the first time it is met.
    fn omit(&mut self, omission: Omission, context: u32) {
        if !self.omissions.contains(&omission) {
            self.omissions.push(omission);
            self.record(Defect::Omitted(omission), context);
        }
    }

    /// The recorded defect classes, in order.
    #[cfg(test)]
    pub(super) fn defects(&self) -> impl Iterator<Item = Defect> + '_ {
        self.tolerance
            .defects()
            .iter()
            .filter_map(|tolerated| match tolerated.defect {
                crate::leniency::Defect::Write(defect) => Some(defect),
                _ => None,
            })
    }
}

/// The bytes the lowering may allocate: the aggregate source limit, charged
/// before every allocation whose size depends on the input. A refused charge
/// allocates nothing and is reported when the current step ends.
#[derive(Debug)]
pub(super) struct Budget {
    used: u64,
    maximum: u64,
    failure: Option<Error>,
}

impl Budget {
    pub(super) fn new(limits: SourceLimits) -> Self {
        Self {
            used: 0,
            maximum: u64::try_from(limits.max_aggregate_bytes()).unwrap_or(u64::MAX),
            failure: None,
        }
    }

    /// Charge `bytes`, or record the limit failure and return `false`.
    pub(super) fn charge(&mut self, bytes: usize) -> bool {
        if self.failure.is_some() {
            return false;
        }
        let used = self
            .used
            .saturating_add(u64::try_from(bytes).unwrap_or(u64::MAX));
        if used > self.maximum {
            self.failure = Some(Error::Limit {
                kind: SourceLimitKind::AggregateBytes,
                observed: used,
                maximum: self.maximum,
            });
            return false;
        }
        self.used = used;
        true
    }

    /// Charge and reserve room for `additional` more items in `items`.
    pub(super) fn reserve_items<T>(&mut self, items: &mut Vec<T>, additional: usize) -> bool {
        if !self.charge(additional.saturating_mul(size_of::<T>())) {
            return false;
        }
        if let Err(source) = items.try_reserve(additional) {
            self.failure = Some(Error::Allocation {
                resource: "lowered Word for DOS document",
                source,
            });
            return false;
        }
        true
    }

    /// Whether a charge was refused.
    fn exhausted(&self) -> bool {
        self.failure.is_some()
    }

    /// The failure a refused charge recorded, if any.
    pub(super) fn check(&mut self) -> Result<()> {
        self.failure.take().map_or(Ok(()), Err)
    }
}

/// A Word for MS-DOS document lowered to the Word 97 representation.
#[derive(Debug)]
pub(crate) struct Lowered {
    pub(crate) version: Version,
    pub(crate) word_document: Vec<u8>,
    pub(crate) table: Vec<u8>,
    /// The repairs and omitted formatting, as [`crate::Defect::Write`]
    /// entries.
    pub(crate) tolerance: ToleranceReport,
    /// The summary sheet's properties.
    pub(crate) metadata: litchi_core::Metadata,
}

/// Lower the Word for MS-DOS file `source`.
///
/// # Errors
///
/// Returns [`Error::UnsupportedWriteVersion`] for a Windows Write document,
/// [`Error::Corrupted`] when `source` has no readable Word for MS-DOS
/// header, and [`Error::Limit`] or [`Error::Allocation`] when the lowered
/// streams exceed `limits`.
pub(crate) fn lower(source: &[u8], limits: SourceLimits) -> Result<Lowered> {
    let header = Header::parse(source)
        .ok_or_else(|| Error::Corrupted("the Word for DOS header is not consistent".to_string()))?;
    if header.version() != Version::WordForDos {
        return Err(Error::UnsupportedWriteVersion(header.version()));
    }
    Lowering::new(source, header, Budget::new(limits)).run()
}

/// A character format: the properties of a run and whether its character
/// is special (a footnote reference or a field character).
type Format = (Character, bool);

/// One story being built: its UTF-16 text and its runs, as story-relative
/// character positions.
#[derive(Debug, Default)]
struct Story {
    text: Vec<u16>,
    /// Character runs: start, end and format index.
    characters: Vec<(u32, u32, u32)>,
    /// Paragraphs: start, end (past the mark) and paragraph format index.
    paragraphs: Vec<(u32, u32, u32)>,
    /// Field characters: position and the `FLD` bytes.
    fields: Vec<(u32, [u8; 2])>,
    /// Footnote references: position and whether the reference is numbered
    /// automatically.
    references: Vec<(u32, bool)>,
}

impl Story {
    fn len(&self) -> u32 {
        u32::try_from(self.text.len()).unwrap_or(u32::MAX)
    }

    fn paragraph_start(&self) -> u32 {
        self.paragraphs.last().map_or(0, |paragraph| paragraph.1)
    }

    fn is_empty(&self) -> bool {
        self.text.is_empty()
    }

    /// Append `unit` with format `format`, extending the last run when it
    /// has the same format.
    fn push(&mut self, unit: u16, format: u32, budget: &mut Budget) {
        // The text may grow to twice its length before it is complete.
        if !budget.charge(2 * size_of::<u16>()) {
            return;
        }
        let at = self.len();
        match self.characters.last_mut() {
            Some(run) if run.2 == format && run.1 == at => run.1 += 1,
            _ => {
                if !budget.charge(RUN_COST) {
                    return;
                }
                self.characters.push((at, at + 1, format));
            },
        }
        self.text.push(unit);
    }

    /// End the open paragraph with `mark` and paragraph format `paragraph`.
    fn end_paragraph(&mut self, mark: u16, format: u32, paragraph: u32, budget: &mut Budget) {
        let start = self.paragraph_start();
        self.push(mark, format, budget);
        if budget.charge(RUN_COST) {
            self.paragraphs.push((start, self.len(), paragraph));
        }
    }

    /// Whether a paragraph is open.
    fn has_open_paragraph(&self) -> bool {
        self.paragraph_start() < self.len()
    }

    /// Append the whole of `other`, whose paragraphs are all ended.
    fn append(&mut self, other: &Story, budget: &mut Budget) {
        let base = self.len();
        let units = other.text.len();
        let runs = other.characters.len()
            + other.paragraphs.len()
            + other.fields.len()
            + other.references.len();
        if !budget.charge(units * 2 + runs * 16) || self.text.try_reserve(units).is_err() {
            return;
        }
        self.text.extend_from_slice(&other.text);
        let shift = |(start, end, index): (u32, u32, u32)| (start + base, end + base, index);
        self.characters
            .extend(other.characters.iter().copied().map(shift));
        self.paragraphs
            .extend(other.paragraphs.iter().copied().map(shift));
        self.fields
            .extend(other.fields.iter().map(|&(at, fld)| (at + base, fld)));
        self.references
            .extend(other.references.iter().map(|&(at, auto)| (at + base, auto)));
    }

    fn clear(&mut self) {
        self.text.clear();
        self.characters.clear();
        self.paragraphs.clear();
        self.fields.clear();
        self.references.clear();
    }
}

/// The six Word 97 header stories of a section ([MS-DOC] 2.8.13): even and
/// odd header, even and odd footer, first-page header and footer.
#[derive(Debug, Default)]
struct HeaderSet {
    stories: [Story; 6],
}

impl HeaderSet {
    /// The slots a running head with code `rhc` prints in.
    fn slots(rhc: u8) -> impl Iterator<Item = usize> {
        let footer = usize::from(rhc & running_head::BOTTOM != 0) * 2;
        [
            (running_head::EVEN, footer),
            (running_head::ODD, footer + 1),
            (running_head::FIRST, footer / 2 + 4),
        ]
        .into_iter()
        .filter(move |&(bit, _)| rhc & bit != 0)
        .map(|(_, slot)| slot)
    }
}

/// One lowered section.
#[derive(Debug)]
struct Section {
    /// The main-text character position just past its section mark.
    end: u32,
    division: Division,
    location: u32,
    headers: HeaderSet,
    /// Whether the division has any running head.
    has_running_heads: bool,
}

struct Lowering<'s> {
    source: &'s [u8],
    header: Header,
    code_page: CodePage,
    report: Report,
    budget: Budget,
    unread: Unread,
    fonts: FontTableBuilder,
    font_slots: [Option<u16>; 64],
    /// The distinct character formats and their index.
    formats: HashMap<Format, u32>,
    format_list: Vec<Format>,
    /// The paragraph runs, whose index is the paragraph format index.
    paragraph_runs: Vec<Run<Paragraph>>,
    character_runs: Vec<Run<Character>>,
    /// The next character and paragraph run to look at.
    character_cursor: usize,
    paragraph_cursor: usize,
    pointers: [(u32, u32); WORD97_PAIRS],
    table: Vec<u8>,
    facing_pages: bool,
}

impl<'s> Lowering<'s> {
    fn new(source: &'s [u8], header: Header, budget: Budget) -> Self {
        Self {
            source,
            code_page: CodePage::Us,
            header,
            report: Report::default(),
            budget,
            unread: Unread::default(),
            fonts: FontTableBuilder::new(),
            font_slots: [None; 64],
            formats: HashMap::new(),
            format_list: Vec::new(),
            paragraph_runs: Vec::new(),
            character_runs: Vec::new(),
            character_cursor: 0,
            paragraph_cursor: 0,
            pointers: [(0, 0); WORD97_PAIRS],
            table: Vec::new(),
            facing_pages: false,
        }
    }

    fn run(mut self) -> Result<Lowered> {
        let text_len = self.header.text_len();
        let text_end = self.header.text_end();
        if u64::from(text_end) > self.source.len() as u64 {
            return Err(Error::Corrupted(format!(
                "the Word for DOS text ends at byte {text_end}, past the end of the file"
            )));
        }
        self.code_page = match CodePage::from_id(self.header.code_page()) {
            Some(code_page) => code_page,
            None => {
                self.report.record(Defect::CodePage, 0x7E);
                CodePage::Multilingual
            },
        };
        let text_bytes = usize::try_from(text_len).unwrap_or(usize::MAX);
        self.budget.charge(text_bytes.saturating_mul(TEXT_COST));
        self.budget.check()?;

        let mut unread = Unread::default();
        self.character_runs = pages::runs(
            self.source,
            self.header.character_pages(),
            text_end,
            &mut self.report,
            &mut self.budget,
            |bytes, _, location| {
                unread.location = location;
                Character::parse(bytes, &mut unread)
            },
        );
        let mut sorted_tabs = None;
        self.paragraph_runs = pages::runs(
            self.source,
            self.header.paragraph_pages(),
            text_end,
            &mut self.report,
            &mut self.budget,
            |bytes, budget, location| {
                // Each stored tab stop is four bytes and decodes to one.
                budget.charge(bytes.len().saturating_sub(22) / 4 * size_of::<Tab>());
                unread.location = location;
                let (paragraph, resorted) = Paragraph::parse(bytes, &mut unread);
                if resorted {
                    sorted_tabs.get_or_insert(location);
                }
                paragraph
            },
        );
        self.unread = unread;
        self.budget.check()?;
        if let Some(location) = sorted_tabs {
            self.report.record(Defect::TabStops, location);
        }

        let (mut footnotes, main_end) = tables::footnotes(
            self.source,
            &self.header,
            &mut self.report,
            &mut self.budget,
        );
        let divisions = tables::divisions(
            self.source,
            &self.header,
            main_end,
            &mut self.report,
            &mut self.budget,
        );
        self.budget.check()?;
        let summary = tables::summary(self.source, &self.header, &mut self.report);

        let checkpoint = (self.report.tolerance.clone(), self.budget.used);
        let (mut main, mut sections) = self.main_story(&divisions, &footnotes);
        self.budget.check()?;
        if main.references.len() != footnotes.len() {
            // A reference on a paragraph end or in a running head leaves its
            // footnote without a reference in the main text. The table is
            // dropped and the main text read again to the end of the text,
            // so the footnote text stays in it. What the first reading
            // recorded and charged is discarded with it.
            (self.report.tolerance, self.budget.used) = checkpoint;
            let location = u32::from(self.header.footnote_pages().start) * PAGE as u32;
            self.report.record(Defect::FootnoteTable, location);
            footnotes.clear();
            let divisions = tables::divisions(
                self.source,
                &self.header,
                self.header.text_len(),
                &mut Report::default(),
                &mut self.budget,
            );
            self.character_cursor = 0;
            self.paragraph_cursor = 0;
            self.facing_pages = false;
            (main, sections) = self.main_story(&divisions, &footnotes);
            self.budget.check()?;
        }
        let notes = self.footnote_story(&footnotes);
        self.budget.check()?;
        let headers = self.header_story(&sections);
        self.budget.check()?;
        self.note_omissions();

        let lowered = self.assemble(&main, &notes, &headers, &sections)?;
        let metadata = summary
            .map(|summary| self.metadata(&summary))
            .unwrap_or_default();
        Ok(Lowered {
            version: Version::WordForDos,
            word_document: lowered,
            table: self.table,
            tolerance: self.report.tolerance,
            metadata,
        })
    }

    /// The character properties of the text byte at character position
    /// `cp`. Positions are asked for in increasing order, so the run cursor
    /// only moves forward.
    fn character_at(&mut self, cp: u32) -> Character {
        let fc = cp + PAGE as u32;
        let runs = &self.character_runs;
        while self
            .character_cursor
            .checked_add(1)
            .is_some_and(|next| next < runs.len() && runs[self.character_cursor].end <= fc)
        {
            self.character_cursor += 1;
        }
        runs.get(self.character_cursor)
            .filter(|run| run.start <= fc && fc < run.end)
            .map_or_else(Character::default, |run| run.properties)
    }

    /// The index of the paragraph run that holds the text byte at `cp`, or
    /// `None` when no run does.
    fn paragraph_at(&mut self, cp: u32) -> Option<u32> {
        let fc = cp + PAGE as u32;
        let runs = &self.paragraph_runs;
        while self
            .paragraph_cursor
            .checked_add(1)
            .is_some_and(|next| next < runs.len() && runs[self.paragraph_cursor].end <= fc)
        {
            self.paragraph_cursor += 1;
        }
        runs.get(self.paragraph_cursor)
            .filter(|run| run.start <= fc && fc < run.end)
            .and_then(|_| u32::try_from(self.paragraph_cursor).ok())
    }

    /// Whether the text byte at `cp` is the last one of its paragraph run.
    fn ends_paragraph_run(&self, cp: u32) -> bool {
        let fc = cp + PAGE as u32;
        self.paragraph_runs
            .get(self.paragraph_cursor)
            .is_some_and(|run| run.end == fc + 1)
    }

    fn paragraph(&self, index: Option<u32>) -> Option<&Paragraph> {
        index
            .and_then(|index| self.paragraph_runs.get(index as usize))
            .map(|run| &run.properties)
    }

    /// The format index of `format`, adding it on first use.
    fn format(&mut self, format: Format) -> u32 {
        if let Some(&index) = self.formats.get(&format) {
            return index;
        }
        let index = u32::try_from(self.format_list.len()).unwrap_or(0);
        if self.budget.charge(RUN_COST) {
            self.formats.insert(format, index);
            self.format_list.push(format);
        }
        index
    }

    /// The Word 97 character for a plain text byte.
    fn unit(&self, byte: u8) -> u16 {
        match byte {
            dos::TAB => character::TAB,
            dos::NEW_LINE | dos::LINE_FEED => character::LINE_BREAK,
            dos::DIVISION => character::PAGE_BREAK,
            dos::OPTIONAL_HYPHEN => character::OPTIONAL_HYPHEN,
            _ => {
                let decoded = self.code_page.decode(byte);
                u16::try_from(u32::from(decoded)).unwrap_or(0xFFFD)
            },
        }
    }

    /// Append the text byte at `cp` (not a paragraph end) to `story`. A
    /// footnote reference (in the main text) or footnote mark (starting a
    /// footnote) that is the footnote character becomes Word 97's
    /// automatically numbered reference; any other mark stays text.
    fn put_byte(&mut self, story: &mut Story, cp: u32, footnote_reference: bool) {
        let byte = self.source[(cp + PAGE as u32) as usize];
        let properties = self.character_at(cp);
        if footnote_reference {
            let auto = byte == dos::FOOTNOTE;
            story.references.push((story.len(), auto));
            if auto {
                let format = self.format((
                    Character {
                        special: false,
                        ..properties
                    },
                    true,
                ));
                story.push(character::FOOTNOTE, format, &mut self.budget);
                return;
            }
        }
        if properties.special {
            if byte == dos::PAGE_NUMBER {
                self.put_page_field(story, properties);
                return;
            }
            self.report
                .record(Defect::SpecialCharacter, cp + PAGE as u32);
        }
        let format = self.format((
            Character {
                special: false,
                ..properties
            },
            false,
        ));
        story.push(self.unit(byte), format, &mut self.budget);
    }

    /// Append a `PAGE` field without a stored result for a page-number
    /// character.
    fn put_page_field(&mut self, story: &mut Story, properties: Character) {
        let special = self.format((
            Character {
                special: false,
                ..properties
            },
            true,
        ));
        let plain = self.format((
            Character {
                special: false,
                ..properties
            },
            false,
        ));
        story
            .fields
            .push((story.len(), [character::FIELD_BEGIN, FIELD_PAGE]));
        story.push(u16::from(character::FIELD_BEGIN), special, &mut self.budget);
        for unit in " PAGE ".encode_utf16() {
            story.push(unit, plain, &mut self.budget);
        }
        story.fields.push((story.len(), [character::FIELD_END, 0]));
        story.push(u16::from(character::FIELD_END), special, &mut self.budget);
    }

    /// The paragraph format index and format of the mark ending a paragraph
    /// whose last text byte is at `cp`.
    fn mark_formats(&mut self, cp: u32) -> (u32, Option<u32>) {
        let properties = self.character_at(cp);
        let format = self.format((
            Character {
                special: false,
                ..properties
            },
            false,
        ));
        (format, self.paragraph_at(cp))
    }

    /// Lower the main text into the main story, moving running heads into
    /// their sections' header stories.
    fn main_story(
        &mut self,
        divisions: &[tables::Division],
        footnotes: &[Footnote],
    ) -> (Story, Vec<Section>) {
        let mut main = Story::default();
        let mut pending = Story::default();
        let mut sections = Vec::new();
        if !self.budget.reserve_items(&mut sections, divisions.len()) {
            return (main, sections);
        }
        let mut references = footnotes.iter().map(|note| note.reference).peekable();
        let mut start = 0u32;
        for division in divisions {
            let end = division.end;
            let mut section = self.section(division);
            let mut cp = start;
            while cp < end {
                if self.budget.exhausted() {
                    return (main, sections);
                }
                let byte = self.source[(cp + PAGE as u32) as usize];
                let next = self.source.get((cp + 1 + PAGE as u32) as usize).copied();
                while references.next_if(|&reference| reference < cp).is_some() {}
                let is_reference = references.next_if_eq(&cp).is_some();
                let ends_division = cp + 1 == end;
                let paragraph_end = match byte {
                    dos::CARRIAGE_RETURN if next == Some(dos::LINE_FEED) && cp + 1 < end => Some(2),
                    dos::CARRIAGE_RETURN => Some(1),
                    dos::DIVISION if ends_division || self.ends_paragraph_run_at(cp) => Some(1),
                    _ => None,
                };
                // A division mark right after a paragraph end only ends the
                // division: the section ends with that paragraph's mark, and
                // the division mark is not a paragraph of its own, which
                // would take the mark's properties and join the next one.
                let follows_paragraph = !pending.has_open_paragraph()
                    && main.text.last() == Some(&character::PARAGRAPH_MARK)
                    && main.len() > sections.last().map_or(0, |s: &Section| s.end);
                if byte == dos::DIVISION && ends_division && follows_paragraph {
                    cp += 1;
                    continue;
                }
                match paragraph_end {
                    Some(width) => {
                        let last_byte = cp + width - 1;
                        let (format, paragraph) = self.mark_formats(last_byte);
                        let page_break = byte == dos::DIVISION && !ends_division;
                        if page_break {
                            pending.push(character::PAGE_BREAK, format, &mut self.budget);
                        }
                        cp += width;
                        self.route(&mut main, &mut pending, &mut section, paragraph, format);
                    },
                    None => {
                        self.put_byte(&mut pending, cp, is_reference);
                        cp += 1;
                    },
                }
            }
            if pending.has_open_paragraph() {
                let (format, paragraph) = self.mark_formats(end.saturating_sub(1));
                self.route(&mut main, &mut pending, &mut section, paragraph, format);
            }
            // A section ends with a paragraph of its own even when its last
            // paragraph was a running head.
            let closed = main.len() > sections.last().map_or(0, |s: &Section| s.end);
            if !closed {
                let format = self.format((Character::default(), false));
                main.end_paragraph(
                    character::PARAGRAPH_MARK,
                    format,
                    u32::MAX,
                    &mut self.budget,
                );
            }
            section.end = main.len();
            sections.push(section);
            start = end;
        }
        if sections.is_empty() {
            let format = self.format((Character::default(), false));
            main.end_paragraph(
                character::PARAGRAPH_MARK,
                format,
                u32::MAX,
                &mut self.budget,
            );
            let mut section = self.section(&tables::Division {
                end: 0,
                properties: None,
            });
            section.end = main.len();
            sections.push(section);
        }
        (main, sections)
    }

    fn ends_paragraph_run_at(&mut self, cp: u32) -> bool {
        self.paragraph_at(cp);
        self.ends_paragraph_run(cp)
    }

    /// End the pending paragraph and move it to the main story, or to the
    /// header stories its running-head code selects.
    fn route(
        &mut self,
        main: &mut Story,
        pending: &mut Story,
        section: &mut Section,
        paragraph: Option<u32>,
        format: u32,
    ) {
        let rhc = self
            .paragraph(paragraph)
            .filter(|properties| properties.is_running_head())
            .map(|properties| properties.running_head);
        let index = paragraph.unwrap_or(u32::MAX);
        match rhc {
            Some(rhc) => {
                pending.end_paragraph(character::PARAGRAPH_MARK, format, index, &mut self.budget);
                section.has_running_heads = true;
                let both = rhc & running_head::ODD != 0 && rhc & running_head::EVEN != 0;
                if !both && rhc & (running_head::ODD | running_head::EVEN) != 0 {
                    self.facing_pages = true;
                }
                for slot in HeaderSet::slots(rhc) {
                    section.headers.stories[slot].append(pending, &mut self.budget);
                }
            },
            None => {
                pending.end_paragraph(character::PARAGRAPH_MARK, format, index, &mut self.budget);
                main.append(pending, &mut self.budget);
            },
        }
        pending.clear();
    }

    /// The section a division starts, with its properties read.
    fn section(&mut self, division: &tables::Division) -> Section {
        let location = division.properties.unwrap_or(0);
        let properties = match division.properties {
            None => Division::default(),
            Some(at) => match tables::division_group(self.source, at) {
                Some(bytes) => {
                    self.unread.location = at;
                    Division::parse(bytes, &mut self.unread)
                },
                None => {
                    self.report.record(Defect::DivisionProperties, at);
                    Division::default()
                },
            },
        };
        Section {
            end: 0,
            division: properties,
            location,
            headers: HeaderSet::default(),
            has_running_heads: false,
        }
    }

    /// Lower the footnote text into the footnote story: each footnote's
    /// paragraphs, then the closing paragraph mark Word 97 keeps after the
    /// last footnote. Returns the story and the end of each footnote in it.
    fn footnote_story(&mut self, footnotes: &[Footnote]) -> (Story, Vec<u32>) {
        let mut story = Story::default();
        let mut ends = Vec::new();
        if footnotes.is_empty() || !self.budget.reserve_items(&mut ends, footnotes.len()) {
            return (story, ends);
        }
        for note in footnotes {
            let mut cp = note.text.start;
            while cp < note.text.end {
                if self.budget.exhausted() {
                    return (story, ends);
                }
                let byte = self.source[(cp + PAGE as u32) as usize];
                let next = self.source.get((cp + 1 + PAGE as u32) as usize).copied();
                if byte == dos::CARRIAGE_RETURN {
                    let width = if next == Some(dos::LINE_FEED) && cp + 1 < note.text.end {
                        2
                    } else {
                        1
                    };
                    self.end_paragraph(&mut story, cp + width - 1);
                    cp += width;
                    continue;
                }
                self.put_byte(&mut story, cp, cp == note.text.start);
                cp += 1;
            }
            if story.has_open_paragraph() {
                self.end_paragraph(&mut story, note.text.end - 1);
            }
            ends.push(story.len());
        }
        let format = self.format((Character::default(), false));
        story.end_paragraph(
            character::PARAGRAPH_MARK,
            format,
            u32::MAX,
            &mut self.budget,
        );
        (story, ends)
    }

    /// End the open paragraph of `story` whose last text byte is at `cp`.
    fn end_paragraph(&mut self, story: &mut Story, cp: u32) {
        let (format, paragraph) = self.mark_formats(cp);
        story.end_paragraph(
            character::PARAGRAPH_MARK,
            format,
            paragraph.unwrap_or(u32::MAX),
            &mut self.budget,
        );
    }

    /// Lay the sections' running heads out as the Word 97 header story
    /// ([MS-DOC] 2.8.13): six empty separator stories, then six stories per
    /// section, each ending with an extra paragraph mark, then the story's
    /// closing paragraph mark. A section without a running head of a kind an
    /// earlier section had gets an empty story of that kind, because Word 97
    /// reads a zero-length story as the previous section's.
    ///
    /// Returns the story and its `PlcfHdd` positions, both empty when no
    /// division has running heads.
    fn header_story(&mut self, sections: &[Section]) -> (Story, Vec<u32>) {
        let mut story = Story::default();
        let mut positions = Vec::new();
        if !sections.iter().any(|section| section.has_running_heads) {
            return (story, positions);
        }
        if !self
            .budget
            .reserve_items(&mut positions, 6 * (sections.len() + 1) + 2)
        {
            return (story, positions);
        }
        let format = self.format((Character::default(), false));
        positions.extend([0; 6]);
        let mut seen = [false; 6];
        for section in sections.iter() {
            for (slot, content) in section.headers.stories.iter().enumerate() {
                positions.push(story.len());
                if !content.is_empty() {
                    story.append(content, &mut self.budget);
                    seen[slot] = true;
                } else if seen[slot] {
                    story.end_paragraph(
                        character::PARAGRAPH_MARK,
                        format,
                        u32::MAX,
                        &mut self.budget,
                    );
                } else {
                    continue;
                }
                story.end_paragraph(
                    character::PARAGRAPH_MARK,
                    format,
                    u32::MAX,
                    &mut self.budget,
                );
            }
        }
        positions.push(story.len());
        story.end_paragraph(
            character::PARAGRAPH_MARK,
            format,
            u32::MAX,
            &mut self.budget,
        );
        positions.push(story.len());
        (story, positions)
    }

    /// Record every formatting kind met that the model does not carry.
    fn note_omissions(&mut self) {
        let mut kinds = std::mem::take(&mut self.unread.kinds);
        kinds.sort_unstable();
        for (kind, location) in kinds {
            self.report.omit(kind, location);
        }
    }

    /// The font table entry of font code `font`, adding it on first use.
    ///
    /// Word for MS-DOS names fonts by family and letter, as its printer
    /// drivers number them: codes 0 to 15 are "modern a" to "modern p",
    /// 16 to 31 "roman a" to "roman p", then eight each of "script",
    /// "foreign", "decor" and "symbol". LibreOffice names them the same way.
    fn font(&mut self, font: u8) -> u16 {
        let slot = usize::from(font & 0x3F);
        if let Some(index) = self.font_slots[slot] {
            return index;
        }
        let (family, first) = match slot {
            0..=15 => ("modern", 0),
            16..=31 => ("roman", 16),
            32..=39 => ("script", 32),
            40..=47 => ("foreign", 40),
            48..=55 => ("decor", 48),
            _ => ("symbol", 56),
        };
        let letter = char::from(b'a' + u8::try_from(slot - first).unwrap_or(0));
        let index = self.fonts.get_or_add(&format!("{family} {letter}"));
        self.font_slots[slot] = Some(index);
        index
    }

    /// Append `bytes` to the lowered table stream and point Word 97 pair
    /// `index` at them.
    fn put(&mut self, index: usize, bytes: &[u8]) -> Result<()> {
        if bytes.is_empty() {
            return Ok(());
        }
        if !self.budget.reserve_items(&mut self.table, bytes.len()) {
            return self.budget.check();
        }
        let at = offset(self.table.len())?;
        self.table.extend_from_slice(bytes);
        self.pointers[index] = (at, offset(bytes.len())?);
        Ok(())
    }

    /// Write the lowered `WordDocument` and table stream.
    fn assemble(
        &mut self,
        main: &Story,
        notes: &(Story, Vec<u32>),
        headers: &(Story, Vec<u32>),
        sections: &[Section],
    ) -> Result<Vec<u8>> {
        let (notes, note_ends) = notes;
        let (headers, header_positions) = headers;
        let ccp_text = main.len();
        // The main text keeps one reference per footnote (see `run`).
        let references = &main.references;
        let ccp_ftn = notes.len();
        let ccp_hdd = headers.len();
        let total = ccp_text
            .checked_add(ccp_ftn)
            .and_then(|count| count.checked_add(ccp_hdd))
            .ok_or_else(|| Error::Corrupted("the lowered text exceeds 32-bit positions".into()))?;
        let text_bytes = usize::try_from(total)
            .unwrap_or(usize::MAX)
            .saturating_mul(2);
        let mut word_document = Vec::new();
        if !self
            .budget
            .reserve_items(&mut word_document, TEXT_BASE + text_bytes + WORD97_PAGE)
        {
            self.budget.check()?;
        }
        word_document.resize(TEXT_BASE, 0);
        for story in [main, notes, headers] {
            for unit in &story.text {
                word_document.extend_from_slice(&unit.to_le_bytes());
            }
        }

        // Character and paragraph formatting.
        let mut grpprls = Vec::new();
        if !self
            .budget
            .reserve_items(&mut grpprls, self.format_list.len())
        {
            self.budget.check()?;
        }
        for index in 0..self.format_list.len() {
            let (properties, special) = self.format_list[index];
            let font = self.font(properties.font);
            let mut grpprl = properties.grpprl(font);
            if special {
                grpprl.extend_from_slice(&crate::sprm_operations::SPRM_C_F_SPEC.to_le_bytes());
                grpprl.push(1);
            }
            self.budget.charge(grpprl.len());
            grpprls.push(grpprl);
        }
        let mut paragraph_grpprls: Vec<Option<Vec<u8>>> = Vec::new();
        if !self
            .budget
            .reserve_items(&mut paragraph_grpprls, self.paragraph_runs.len())
        {
            self.budget.check()?;
        }
        paragraph_grpprls.resize(self.paragraph_runs.len(), None);
        let mut characters = ChpxFkpBuilder::new();
        let mut paragraphs = PapxFkpBuilder::new();
        let mut base = 0u32;
        for story in [main, notes, headers] {
            for &(start, end, format) in &story.characters {
                let grpprl = grpprls.get(format as usize).cloned().unwrap_or_default();
                characters.add_entry(position(base + start), position(base + end), grpprl);
            }
            for &(start, end, index) in &story.paragraphs {
                let grpprl = match self.paragraph_runs.get(index as usize) {
                    Some(run) => paragraph_grpprls[index as usize]
                        .get_or_insert_with(|| run.properties.grpprl())
                        .clone(),
                    None => Vec::new(),
                };
                self.budget.charge(grpprl.len());
                paragraphs.add_entry(position(base + start), position(base + end), grpprl);
            }
            base += story.len();
        }
        self.budget.check()?;
        let lowering_error = |error: std::io::Error| {
            Error::InvalidFormat(format!("lowered Word for DOS formatting: {error}"))
        };
        let character_pages = characters.generate_pages().map_err(lowering_error)?;
        let paragraph_pages = paragraphs.generate_pages().map_err(lowering_error)?;
        for (pages, index) in [
            (character_pages, pointer::PLCFBTE_CHPX),
            (paragraph_pages, pointer::PLCFBTE_PAPX),
        ] {
            let first = word_document.len().next_multiple_of(WORD97_PAGE);
            let added = first - word_document.len() + pages.pages.len() * WORD97_PAGE;
            if !self.budget.reserve_items(&mut word_document, added) {
                self.budget.check()?;
            }
            word_document.resize(first, 0);
            for page in &pages.pages {
                word_document.extend_from_slice(page);
            }
            let first_page = offset(first / WORD97_PAGE)?;
            let table =
                crate::writer::bin_table::generate_bin_table_from_pages(&pages.ranges, first_page);
            self.put(index, &table)?;
        }

        // Section properties.
        let mut ends = Vec::with_capacity(sections.len());
        let mut offsets = Vec::with_capacity(sections.len());
        for section in sections {
            let (grpprl, clamped) = section.division.grpprl(section.has_running_heads);
            if clamped {
                self.report.record(Defect::PageGeometry, section.location);
            }
            if !self
                .budget
                .reserve_items(&mut word_document, grpprl.len() + 2)
            {
                self.budget.check()?;
            }
            offsets.push(offset(word_document.len())?);
            let size = u16::try_from(grpprl.len()).unwrap_or(0);
            word_document.extend_from_slice(&size.to_le_bytes());
            word_document.extend_from_slice(&grpprl);
            ends.push(section.end);
        }
        let section_table =
            crate::writer::section::generate_section_table_with_sepx(ccp_text, &ends, &offsets);
        self.put(pointer::PLCFSED, &section_table)?;

        let stylesheet = crate::writer::stylesheet::generate_stylesheet(&[], None)
            .map_err(|error| Error::InvalidFormat(error.to_string()))?;
        self.put(pointer::STSHF, &stylesheet)?;
        let fonts = self.fonts.generate();
        self.put(pointer::STTBF_FFN, &fonts)?;

        if ccp_ftn > 0 {
            let mut plcf = Vec::with_capacity(references.len() * 6 + 4);
            for &(at, _) in references {
                plcf.extend_from_slice(&at.to_le_bytes());
            }
            plcf.extend_from_slice(&ccp_text.to_le_bytes());
            for &(_, auto) in references {
                plcf.extend_from_slice(&u16::from(auto).to_le_bytes());
            }
            self.put(pointer::PLCFFND_REF, &plcf)?;
            let mut plcf = Vec::with_capacity(note_ends.len() * 4 + 8);
            plcf.extend_from_slice(&0u32.to_le_bytes());
            for end in note_ends {
                plcf.extend_from_slice(&end.to_le_bytes());
            }
            plcf.extend_from_slice(&ccp_ftn.to_le_bytes());
            self.put(pointer::PLCFFND_TXT, &plcf)?;
        }
        if ccp_hdd > 0 {
            let plcf: Vec<u8> = header_positions
                .iter()
                .flat_map(|cp| cp.to_le_bytes())
                .collect();
            self.put(pointer::PLCFHDD, &plcf)?;
        }
        for (story, index) in [
            (main, pointer::PLCFFLD_MOM),
            (notes, pointer::PLCFFLD_FTN),
            (headers, pointer::PLCFFLD_HDR),
        ] {
            if story.fields.is_empty() {
                continue;
            }
            let mut plcf = Vec::with_capacity(story.fields.len() * 6 + 4);
            for &(at, _) in &story.fields {
                plcf.extend_from_slice(&at.to_le_bytes());
            }
            plcf.extend_from_slice(&story.len().to_le_bytes());
            for (_, fld) in &story.fields {
                plcf.extend_from_slice(fld);
            }
            self.put(index, &plcf)?;
        }

        let has_header = sections.iter().any(|section| {
            section.headers.stories[..2]
                .iter()
                .chain(&section.headers.stories[4..5])
                .any(|story| !story.is_empty())
        });
        let has_footer = sections.iter().any(|section| {
            section.headers.stories[2..4]
                .iter()
                .chain(&section.headers.stories[5..])
                .any(|story| !story.is_empty())
        });
        let mut dop = crate::parts::document_properties::DocumentProperties::word97_writer_bytes(
            self.facing_pages,
            has_header,
            has_footer,
        );
        let tab = self.header.default_tab_twips();
        if tab != 0 {
            dop[10..12].copy_from_slice(&tab.to_le_bytes());
        }
        self.put(pointer::DOP, &dop)?;

        // One Unicode piece holds every story ([MS-DOC] 2.9.177 `Pcd`).
        let mut clx = vec![0x02];
        clx.extend_from_slice(&16u32.to_le_bytes());
        clx.extend_from_slice(&0u32.to_le_bytes());
        clx.extend_from_slice(&total.to_le_bytes());
        clx.extend_from_slice(&0u16.to_le_bytes());
        clx.extend_from_slice(&offset(TEXT_BASE)?.to_le_bytes());
        clx.extend_from_slice(&0u16.to_le_bytes());
        self.put(pointer::CLX, &clx)?;
        self.budget.check()?;

        self.write_fib(&mut word_document, [ccp_text, ccp_ftn, ccp_hdd])?;
        Ok(word_document)
    }

    /// Write the Word 97 FIB ([MS-DOC] 2.5.1) at the start of the lowered
    /// `WordDocument`: a complex (piece-table) English document whose tables
    /// are in `1Table`.
    fn write_fib(&self, word_document: &mut [u8], counts: [u32; 3]) -> Result<()> {
        let length = offset(word_document.len())?;
        let fib = &mut word_document[..FIB_LEN];
        let put16 = |fib: &mut [u8], at: usize, value: u16| {
            fib[at..at + 2].copy_from_slice(&value.to_le_bytes());
        };
        let put32 = |fib: &mut [u8], at: usize, value: u32| {
            fib[at..at + 4].copy_from_slice(&value.to_le_bytes());
        };
        put16(fib, 0, 0xA5EC);
        put16(fib, 2, 0x00C1);
        put16(fib, 6, 0x0409);
        put16(fib, 10, 0x0004 | 0x0200);
        put16(fib, 12, 0x00BF);
        put16(fib, 32, 14);
        put16(fib, 60, 0x0409);
        put16(fib, 62, 22);
        put32(fib, 64, length);
        for (index, count) in counts.into_iter().enumerate() {
            put32(fib, 76 + index * 4, count);
        }
        put16(fib, 152, u16::try_from(WORD97_PAIRS).unwrap_or(0));
        for (index, (fc, lcb)) in self.pointers.iter().enumerate() {
            put32(fib, 154 + index * 8, *fc);
            put32(fib, 158 + index * 8, *lcb);
        }
        Ok(())
    }

    /// The summary sheet as document metadata, decoded in the document's
    /// code page.
    fn metadata(&self, summary: &Summary) -> litchi_core::Metadata {
        let text = |bytes: &[u8]| {
            let value: String = bytes
                .iter()
                .map(|&byte| self.code_page.decode(byte))
                .collect();
            let value = value.trim().to_string();
            (!value.is_empty()).then_some(value)
        };
        litchi_core::Metadata {
            title: text(&summary.title),
            author: text(&summary.author),
            last_modified_by: text(&summary.operator),
            keywords: text(&summary.keywords).into_iter().collect(),
            description: text(&summary.comments),
            revision: text(&summary.version),
            created: date(&summary.created),
            modified: date(&summary.revised),
            ..litchi_core::Metadata::default()
        }
    }
}

/// A summary-sheet date, `M/D/YY` with one- or two-digit fields, as a
/// zone-less midnight of a year in the 1900s.
fn date(bytes: &[u8]) -> Option<litchi_core::metadata::Timestamp> {
    let text = std::str::from_utf8(bytes).ok()?;
    let mut fields = text
        .trim()
        .split('/')
        .map(|field| field.trim().parse::<u32>().ok());
    let (month, day, year) = (fields.next()??, fields.next()??, fields.next()??);
    if fields.next().is_some() || year > 99 {
        return None;
    }
    litchi_core::metadata::Timestamp::parse(&format!(
        "{}-{month:02}-{day:02}T00:00:00",
        1900 + year
    ))
    .ok()
}

/// The Word 97 file position of lowered character position `cp`.
fn position(cp: u32) -> u32 {
    u32::try_from(TEXT_BASE as u64 + 2 * u64::from(cp)).unwrap_or(u32::MAX)
}

fn offset(value: usize) -> Result<u32> {
    u32::try_from(value)
        .map_err(|_| Error::Corrupted("the lowered streams exceed 32-bit offsets".into()))
}
