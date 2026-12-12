//! Proper paragraph extraction from binary structures.
//!
//! Based on Apache POI's HWPF paragraph parsing logic, this module
//! extracts paragraphs using reconstructed paragraph and character FKP runs.
//!
//! Paragraphs end at paragraph marks and cell marks. Each takes the
//! properties of its paragraph mark ([MS-DOC] 2.4.6.1), which in a
//! fast-saved file can lie in a piece apart from the paragraph's text.
//! A section mark (0x0C) that ends its PAP run also ends a paragraph in
//! the file. The reader joins that paragraph with the next one unless the
//! section separates a body paragraph from a following table. A
//! joined paragraph takes the properties of its first part when text
//! precedes the section mark; a section mark alone at its start leaves the
//! properties of the following part.

use super::super::package::Result;
use super::chp::{
    CharacterLayer, CharacterProperties, CharacterSource, FormatChecks, OfficeToggles, RunSources,
};
use super::chp_bin_table::{CharacterFormat, ChpBinTable, ResolvedCharacterFormat};
use super::pap::ParagraphProperties;
#[cfg(test)]
use super::pap_bin_table::ParagraphRun;
use super::pap_bin_table::{PapBinTable, StoredParagraphRun};
use super::styles::StyleSheet;
use super::tap::{StyleRows, TableStyleCondition, matching_table_style_conditions};
use super::text::CpOffsets;
use crate::cp_range::CpRange;
use crate::sprm::Grpprl;
use crate::sprm_operations::{SPRM_C_ISTD, get_sprm_type};
use std::ops::ControlFlow;
use std::sync::{Arc, Mutex, OnceLock};

/// One extracted paragraph: its text without the mark, its properties, its
/// merged character runs, and where it sits.
#[derive(Debug)]
#[non_exhaustive]
pub struct ExtractedParagraph {
    /// The paragraph's text, without its paragraph or cell mark.
    pub text: String,
    /// The paragraph's properties.
    pub properties: ParagraphProperties,
    /// The paragraph's character runs, adjacent runs with equal properties
    /// merged.
    pub runs: Vec<ExtractedRun>,
    /// The paragraph's CPs, its mark included; `None` for the fallback
    /// paragraph of a range that holds no paragraph (see
    /// [`ParagraphExtractor::extract_paragraphs`]).
    pub range: Option<CpRange>,
    /// Whether the last CP of `range` is its paragraph, cell, row or
    /// section mark. A section mark is separate when a table follows it.
    pub marked: bool,
}

/// One merged character run of an extracted paragraph.
#[derive(Debug, Clone, PartialEq)]
#[non_exhaustive]
pub struct ExtractedRun {
    /// The run's text.
    pub text: String,
    /// The run's properties, cascaded from its styles.
    pub properties: CharacterProperties,
    /// The run's CPs: from its first source run's start to its last one's
    /// end, inside the paragraph's text.
    pub range: CpRange,
}

/// Paragraph projection used inside a document. Formatting remains shared
/// until a caller explicitly requests the owned extraction records.
pub(crate) struct SharedParagraph {
    pub(crate) properties: Arc<ParagraphProperties>,
    pub(crate) runs: Vec<SharedRun>,
    pub(crate) range: Option<CpRange>,
    pub(crate) marked: bool,
}

#[derive(Debug, PartialEq)]
pub(crate) struct SharedRun {
    pub(crate) text: String,
    pub(crate) properties: Arc<CharacterProperties>,
    pub(crate) source: RunSources,
    /// Inline presentation used for both run boundaries and text export.
    pub(crate) inline: Option<Arc<CharacterProperties>>,
    pub(crate) range: CpRange,
}

#[derive(Debug)]
struct TableTextContext {
    style_index: u16,
    conditions: Vec<TableStyleCondition>,
}

/// Paragraph extractor using binary structures.
///
/// Based on Apache POI's `ParagraphPropertiesTable` (`PAPBinTable`) and
/// `CharacterPropertiesTable` (`CHPBinTable`).
pub struct ParagraphExtractor<'a> {
    /// Paragraph property bin table (shared reference to avoid re-parsing)
    pap_bin_table: Option<&'a PapBinTable>,
    /// Character property bin table (shared reference to avoid re-parsing)
    chp_bin_table: Option<&'a ChpBinTable>,
    /// The extracted text (shared via Arc to avoid cloning, thread-safe)
    text: Arc<String>,
    /// Text piece character positions
    text_ranges: Arc<CpOffsets>, // UTF-16 CP boundary -> UTF-8 byte offset
    /// Character position range to extract (for subdocuments)
    cp_range: Option<(u32, u32)>,
    /// Stylesheet used to apply paragraph-style character properties.
    stylesheet: Option<&'a StyleSheet>,
    /// Ascending CPs of every cell mark (U+0007), built on first use so the
    /// per-paragraph table lookup does not rescan the row's text.
    cell_marks: OnceLock<Vec<u32>>,
    table_section_ends: &'a [u32],
    /// The table block resolved for the previous table paragraph.
    table_span: Mutex<Option<Arc<TableSpan<'a>>>>,
    paragraph_style: Mutex<Option<(u16, Arc<[u8]>)>>,
}

/// Forward paragraph decoder over one Word story range.
///
/// The cursor scans paragraph marks once and decodes each span only when it
/// is requested. It keeps the decoded text and binary property tables shared,
/// but never searches from the beginning for a later ordinal.
pub(crate) struct ParagraphCursor<'a> {
    extractor: ParagraphExtractor<'a>,
    byte_offset: usize,
    current_cp: u32,
    doc_start_cp: u32,
    doc_end_cp: u32,
    paragraph_start: u32,
    finished: bool,
    emitted: bool,
}

/// A block of consecutive PAP runs at one table depth or deeper.
struct TableSpan<'a> {
    depth: u32,
    start: usize,
    end: usize,
    /// Indices of the runs that end a row at exactly `depth`.
    row_ends: Vec<usize>,
    /// Ascending CPs of the block's cell marks whose paragraph is at exactly
    /// `depth`.
    cell_marks: Vec<u32>,
    /// The row-end runs' table properties, when every row carries them.
    style_rows: Option<StyleRows<'a>>,
}

impl<'a> ParagraphExtractor<'a> {
    /// Create a new paragraph extractor.
    ///
    /// # Arguments
    ///
    /// * `text` - Extracted document text (shared via Arc, thread-safe)
    /// * `pap_bin_table` - Pre-parsed paragraph property bin table
    /// * `chp_bin_table` - Pre-parsed character property bin table (avoids re-parsing)
    pub fn new(
        text: Arc<String>,
        pap_bin_table: Option<&'a PapBinTable>,
        chp_bin_table: Option<&'a ChpBinTable>,
    ) -> Result<Self> {
        // Build text ranges for mapping CPs to text offsets
        let text_ranges = Arc::new(Self::build_text_ranges(&text));

        Ok(Self {
            pap_bin_table,
            chp_bin_table,
            text,
            text_ranges,
            cp_range: None,
            stylesheet: None,
            cell_marks: OnceLock::new(),
            table_section_ends: &[],
            table_span: Mutex::new(None),
            paragraph_style: Mutex::new(None),
        })
    }

    /// Create a new paragraph extractor for a specific character position range.
    ///
    /// This is used to extract paragraphs from subdocuments (footnotes, headers, etc.).
    ///
    /// # Arguments
    ///
    /// * `text` - Extracted document text (shared via Arc, thread-safe)
    /// * `pap_bin_table` - Pre-parsed paragraph property bin table
    /// * `chp_bin_table` - Pre-parsed character property bin table (avoids re-parsing)
    /// * `cp_range` - Character position range (`start_cp`, `end_cp`)
    pub fn new_with_range(
        text: Arc<String>,
        pap_bin_table: Option<&'a PapBinTable>,
        chp_bin_table: Option<&'a ChpBinTable>,
        cp_range: (u32, u32),
    ) -> Result<Self> {
        let mut extractor = Self::new(text, pap_bin_table, chp_bin_table)?;
        extractor.cp_range = Some(cp_range);
        Ok(extractor)
    }

    /// Create a range extractor while reusing the decoded text's CP boundary map.
    pub(crate) fn new_with_range_and_stylesheet_and_shared_ranges(
        text: Arc<String>,
        text_ranges: Arc<CpOffsets>,
        pap_bin_table: Option<&'a PapBinTable>,
        chp_bin_table: Option<&'a ChpBinTable>,
        cp_range: (u32, u32),
        stylesheet: Option<&'a StyleSheet>,
    ) -> Result<Self> {
        Ok(Self::new_with_story_range(
            text,
            text_ranges,
            pap_bin_table,
            chp_bin_table,
            cp_range,
            stylesheet,
        ))
    }

    /// [`Self::new_with_range_and_stylesheet_and_shared_ranges`], which
    /// cannot fail.
    pub(crate) fn new_with_story_range(
        text: Arc<String>,
        text_ranges: Arc<CpOffsets>,
        pap_bin_table: Option<&'a PapBinTable>,
        chp_bin_table: Option<&'a ChpBinTable>,
        cp_range: (u32, u32),
        stylesheet: Option<&'a StyleSheet>,
    ) -> Self {
        Self {
            pap_bin_table,
            chp_bin_table,
            text,
            text_ranges,
            cp_range: Some(cp_range),
            stylesheet,
            cell_marks: OnceLock::new(),
            table_section_ends: &[],
            table_span: Mutex::new(None),
            paragraph_style: Mutex::new(None),
        }
    }

    /// Supply verified ends of main-story sections followed by a table.
    pub(crate) fn with_table_section_ends(mut self, ends: &'a [u32]) -> Self {
        self.table_section_ends = ends;
        self
    }

    fn is_paragraph_mark(&self, ch: char, end: u32) -> bool {
        matches!(ch, '\r' | '\x07') || (ch == '\x0c' && self.is_table_section_end(end))
    }

    pub(crate) fn is_table_section_end(&self, end: u32) -> bool {
        self.table_section_ends.binary_search(&end).is_ok()
    }

    /// Turn this extractor into a forward decoder over its configured story
    /// range. The extractor is moved into the cursor so each paragraph uses
    /// the same parsed property tables and text boundary map.
    pub(crate) fn into_cursor(self) -> ParagraphCursor<'a> {
        ParagraphCursor::new(self)
    }

    /// Build mapping from character positions to text offsets.
    fn build_text_ranges(text: &str) -> CpOffsets {
        CpOffsets::new(text, text.encode_utf16().count())
    }

    /// The CPs of every cell mark in the text, in ascending order.
    fn cell_marks(&self) -> &[u32] {
        self.cell_marks.get_or_init(|| {
            let mut marks = Vec::new();
            let mut cp = 0u32;
            for ch in self.text.chars() {
                if ch == '\u{7}' {
                    marks.push(cp);
                }
                cp = cp.saturating_add(ch.len_utf16() as u32);
            }
            marks
        })
    }

    /// The extractor's CP range: the configured one, or the whole text.
    fn bounds(&self) -> (u32, u32) {
        let doc_start_cp = self.cp_range.map_or(0, |(start, _)| start);
        let doc_end_cp = self
            .cp_range
            .map_or_else(|| self.text_ranges.units as u32, |(_, end)| end);
        (doc_start_cp, doc_end_cp)
    }

    /// Visit, in order, the paragraph spans `[start, end)` of the extractor's
    /// range, each with its mark (if any) as its last CP.
    ///
    /// A paragraph ends after each paragraph mark (U+000D) or cell mark
    /// (U+0007) that lies in the range; text after the last mark forms one
    /// more paragraph that ends at the range's end or the text's end,
    /// whichever comes first. Empty spans are skipped.
    ///
    /// The scan starts at the character that holds the range's first CP, so
    /// it costs the range, not the text before it. A range that starts in the
    /// middle of a surrogate pair starts at that pair, which is never a mark;
    /// a range past the text's end holds no span.
    pub(crate) fn for_each_span<B>(
        &self,
        mut visit: impl FnMut(u32, u32) -> ControlFlow<B>,
    ) -> Option<B> {
        let (doc_start_cp, doc_end_cp) = self.bounds();
        let cp_count = self.text_ranges.units;
        let first = usize::try_from(doc_start_cp)
            .unwrap_or(usize::MAX)
            .min(cp_count);
        let first_byte = self.text_ranges.offset(first);
        // A CP inside a surrogate pair maps to the pair's first byte; the
        // pair's character starts one CP earlier.
        let first_cp =
            if first > 0 && first < cp_count && self.text_ranges.offset(first - 1) == first_byte {
                first - 1
            } else {
                first
            };
        let mut current_cp = first_cp as u32;
        let mut paragraph_start = doc_start_cp;

        for c in self.text[first_byte..].chars() {
            let next_cp = current_cp + c.len_utf16() as u32;
            if next_cp <= doc_start_cp {
                current_cp = next_cp;
                continue;
            }
            if current_cp >= doc_end_cp {
                break;
            }
            if self.is_paragraph_mark(c, next_cp) && next_cp <= doc_end_cp {
                if paragraph_start < next_cp
                    && let ControlFlow::Break(value) = visit(paragraph_start, next_cp)
                {
                    return Some(value);
                }
                paragraph_start = next_cp;
            }
            current_cp = next_cp;
        }

        if current_cp > doc_start_cp {
            let paragraph_end = current_cp.min(doc_end_cp);
            if paragraph_start < paragraph_end
                && let ControlFlow::Break(value) = visit(paragraph_start, paragraph_end)
            {
                return Some(value);
            }
        }
        None
    }

    /// The paragraph spans of the extractor's range, in order; see
    /// [`Self::for_each_span`].
    pub(crate) fn paragraph_spans(&self) -> Vec<(u32, u32)> {
        let mut spans = Vec::new();
        self.for_each_span::<()>(|start, end| {
            spans.push((start, end));
            ControlFlow::Continue(())
        });
        spans
    }

    /// Whether a range that holds no paragraph span yields the fallback
    /// paragraph: one paragraph with the whole decoded text.
    ///
    /// That happens only when the range lies past the decoded text, which a
    /// FIB whose story counts exceed the text describes. The fallback is the
    /// established reading of such files and is kept as it is.
    pub(crate) fn has_fallback_paragraph(&self) -> bool {
        !self.text.is_empty()
    }

    /// Extract paragraphs with properties.
    ///
    /// Returns every paragraph of the extractor's range in order, each with
    /// its properties, merged character runs and CP range. A range that holds
    /// no paragraph but lies past a non-empty decoded text yields one
    /// fallback paragraph with the whole text and no CP range.
    ///
    /// Based on MS-DOC specification and Apache POI's approach:
    /// Paragraphs in Word documents are delimited by CR (\r = 0x000D) characters.
    /// The PAP PLCF stores formatting properties, but doesn't define paragraph boundaries.
    pub fn extract_paragraphs(&self) -> Result<Vec<ExtractedParagraph>> {
        self.shared_paragraphs().map(|paragraphs| {
            paragraphs
                .into_iter()
                .map(|p| self.owned_paragraph(p))
                .collect()
        })
    }

    fn owned_paragraph(&self, paragraph: SharedParagraph) -> ExtractedParagraph {
        let text = match paragraph.range {
            Some(range) => {
                self.extract_text_range(range.start(), range.end() - u32::from(paragraph.marked))
            },
            None => self.text.as_ref().clone(),
        };
        ExtractedParagraph {
            text,
            properties: Arc::unwrap_or_clone(paragraph.properties),
            runs: paragraph
                .runs
                .into_iter()
                .map(|r| ExtractedRun {
                    text: r.text,
                    properties: Arc::unwrap_or_clone(r.properties),
                    range: r.range,
                })
                .collect(),
            range: paragraph.range,
            marked: paragraph.marked,
        }
    }

    pub(crate) fn shared_paragraphs(&self) -> Result<Vec<SharedParagraph>> {
        let spans = self.paragraph_spans();
        let mut paragraphs = Vec::with_capacity(spans.len());
        for (start, end) in spans {
            paragraphs.push(self.extract_span(start, end)?);
        }

        if paragraphs.is_empty() && self.has_fallback_paragraph() {
            paragraphs.push(self.extract_fallback()?);
        }

        Ok(paragraphs)
    }

    /// The fallback paragraph of a range that holds no paragraph span; see
    /// [`Self::has_fallback_paragraph`].
    pub(crate) fn extract_fallback(&self) -> Result<SharedParagraph> {
        let (doc_start_cp, doc_end_cp) = self.bounds();
        let runs = self.extract_runs(doc_start_cp, doc_end_cp, None, &[])?;
        Ok(SharedParagraph {
            properties: Arc::default(),
            runs,
            range: None,
            marked: false,
        })
    }

    /// Extract one paragraph without materializing the surrounding paragraph collection.
    ///
    /// The second return value is the number of paragraphs in this range when the requested
    /// position is not present. A caller walking multiple subdocuments can use it to adjust the
    /// remaining ordinal without rescanning a range that has already been visited.
    pub(crate) fn extract_paragraph_at(
        &self,
        position: usize,
    ) -> Result<(Option<SharedParagraph>, usize)> {
        let (range, paragraph_count) = self.find_paragraph_range(position);
        if let Some((start, end)) = range {
            return Ok((Some(self.extract_span(start, end)?), 0));
        }

        // Preserve the existing extractor fallback for a non-empty range that contains no
        // structural paragraph mark. This is observable on malformed/minimal DOC input.
        if paragraph_count == 0 && self.has_fallback_paragraph() {
            if position != 0 {
                return Ok((None, 1));
            }
            return Ok((Some(self.extract_fallback()?), 1));
        }

        Ok((None, paragraph_count))
    }

    /// Find one paragraph range while scanning only as far as the requested ordinal.
    fn find_paragraph_range(&self, position: usize) -> (Option<(u32, u32)>, usize) {
        let mut paragraph_index = 0usize;
        let found = self.for_each_span(|start, end| {
            if paragraph_index == position {
                return ControlFlow::Break((start, end));
            }
            paragraph_index += 1;
            ControlFlow::Continue(())
        });
        match found {
            Some(span) => (Some(span), position),
            None => (None, paragraph_index),
        }
    }

    /// Count the logical paragraphs in a UTF-16 character-position range.
    ///
    /// Paragraph counting is intentionally independent from semantic extraction: it only
    /// classifies the structural paragraph and table-cell terminators and therefore does not
    /// parse PAP/CHP runs, styles, images, or formulas. The fallback for non-empty source text
    /// with no structural terminator matches [`Self::extract_paragraphs`] exactly.
    pub(crate) fn count_paragraphs_in_range(text: &str, cp_range: (u32, u32)) -> usize {
        let (doc_start_cp, doc_end_cp) = cp_range;
        let mut paragraph_count = 0usize;
        let mut current_cp = 0u32;
        let mut has_text = false;
        let mut last_boundary = doc_start_cp;

        for character in text.chars() {
            let next_cp = current_cp.saturating_add(character.len_utf16() as u32);
            if next_cp <= doc_start_cp {
                current_cp = next_cp;
                continue;
            }
            if current_cp >= doc_end_cp {
                break;
            }
            has_text = true;
            if matches!(character, '\r' | '\u{7}') && next_cp <= doc_end_cp {
                paragraph_count = paragraph_count.saturating_add(1);
                last_boundary = next_cp;
            }
            current_cp = next_cp;
        }

        // `extract_paragraphs` appends a final boundary for trailing text, including text that
        // ends before an over-large requested range. A range with only structural markers already
        // has one paragraph per marker and must not receive an additional fallback paragraph.
        if paragraph_count == 0 && !text.is_empty() {
            return 1;
        }
        if has_text
            && current_cp.min(doc_end_cp) > doc_start_cp
            && current_cp.min(doc_end_cp) > last_boundary
        {
            paragraph_count = paragraph_count.saturating_add(1);
        }

        paragraph_count
    }

    /// Extract the paragraph spanning `para_start..para_end`, preserving the
    /// same PAP/CHP/style cascade as enumeration.
    pub(crate) fn extract_span(&self, para_start: u32, para_end: u32) -> Result<SharedParagraph> {
        // Extract paragraph text (excluding the CR marker itself)
        let terminator = self.text_slice(para_end - 1, para_end);
        let marked = terminator
            .chars()
            .next()
            .is_some_and(|c| self.is_paragraph_mark(c, para_end));
        let paragraph_run = self.paragraph_run(para_start, para_end);
        let mut para_props = paragraph_run
            .map(|run| run.properties.clone())
            .unwrap_or_default();
        let at = paragraph_run.map_or(para_start, |run| run.start_cp.max(para_start));
        let table_context = self.table_text_context(at, &para_props);
        let (table_papx, table_chpx) =
            if let (Some(stylesheet), Some(context)) = (self.stylesheet, table_context.as_ref()) {
                let (_, paragraph, character) = stylesheet
                    .resolve_table_text_style_sprms_for_conditions(
                        context.style_index,
                        &context.conditions,
                    )?;
                (paragraph, character)
            } else {
                (Vec::new(), Vec::new())
            };
        if let (Some(stylesheet), Some(paragraph_run)) = (self.stylesheet, paragraph_run)
            && !table_papx.is_empty()
        {
            let mut styled = ParagraphProperties::cascade_table_style(
                &table_papx,
                paragraph_run.initial_style_index,
                &paragraph_run.direct_grpprl,
                stylesheet,
            )?;
            // Table membership is a direct paragraph property ([MS-DOC]
            // §2.4.3): a table style's paragraph formatting cannot move a
            // paragraph into, out of or across tables, so the structure stays
            // the one every structural reader groups by.
            keep_table_structure(&para_props, &mut styled);
            para_props = Arc::new(styled);
        }
        if para_props.is_table_cell_end != (terminator == "\u{7}") {
            Arc::make_mut(&mut para_props).is_table_cell_end = terminator == "\u{7}";
        }

        // Extract character runs within this paragraph (excluding the CR)
        let para_text_end = if marked { para_end - 1 } else { para_end };
        let runs = self.extract_runs(
            para_start,
            para_text_end,
            para_props.style_index,
            &table_chpx,
        )?;

        Ok(SharedParagraph {
            properties: para_props,
            runs,
            range: CpRange::new(para_start, para_end),
            marked,
        })
    }

    /// The PAP run whose properties the paragraph `para_start..para_end`
    /// takes: that of its paragraph mark ([`PapBinTable::paragraph_run`]).
    ///
    /// A section mark (0x0C) whose PAP run ends with it also ends a paragraph
    /// ([MS-DOC] 2.4.2), but paragraphs are split at paragraph and cell marks
    /// only, so such a paragraph is read with the next. When text precedes
    /// that section mark, the joined paragraph keeps the properties of this
    /// first part, whose text it starts with; a section mark alone at its
    /// start leaves the properties to the following part.
    pub(crate) fn paragraph_run(
        &self,
        para_start: u32,
        para_end: u32,
    ) -> Option<StoredParagraphRun<'a>> {
        self.pap_bin_table?.paragraph_run_for_text(
            para_start,
            para_end,
            self.text_slice(para_start, para_end),
        )
    }

    /// The text of a character position range, empty when the range is not
    /// one of whole characters of the text.
    fn text_slice(&self, cp_start: u32, cp_end: u32) -> &str {
        if (cp_end as usize) > self.text_ranges.units || cp_start >= cp_end {
            return "";
        }
        &self.text
            [self.text_ranges.offset(cp_start as usize)..self.text_ranges.offset(cp_end as usize)]
    }

    /// Extract text for a character position range.
    fn extract_text_range(&self, cp_start: u32, cp_end: u32) -> String {
        let end = cp_end.min(self.text_ranges.units as u32);
        self.text_slice(cp_start, end).to_owned()
    }

    /// The block of PAP runs at `depth` or deeper around `current`, with the
    /// row-end runs at exactly `depth`.
    ///
    /// Every paragraph of a table resolves the same block, so the last block
    /// is kept: without it each paragraph would rescan the whole table.
    fn table_span(&self, table: &'a PapBinTable, current: usize, depth: u32) -> Arc<TableSpan<'a>> {
        let runs = table.spans();
        // A run shallower than `depth` bounds the block for every other run,
        // so only a run inside the block may reuse or seed the cache.
        let member = table.format_at(current).properties.table_depth() >= depth;
        if member
            && let Ok(cache) = self.table_span.lock()
            && let Some(span) = cache.as_ref()
            && span.depth == depth
            && (span.start..span.end).contains(&current)
        {
            return Arc::clone(span);
        }

        let mut start = current;
        while start > 0 {
            if table.format_at(start - 1).properties.table_depth() < depth {
                break;
            }
            start -= 1;
        }
        let mut end = current + 1;
        while end < runs.len() {
            if table.format_at(end).properties.table_depth() < depth {
                break;
            }
            end += 1;
        }
        let row_ends = (start..end)
            .filter(|&index| {
                let properties = &table.format_at(index).properties;
                properties.table_depth() == depth && properties.is_table_row_end
            })
            .collect::<Vec<_>>();
        let marks = self.cell_marks();
        let first_mark = marks.partition_point(|&mark| mark < runs[start].start_cp);
        let last_mark = marks.partition_point(|&mark| mark < runs[end - 1].end_cp);
        let cell_marks = marks
            .get(first_mark..last_mark)
            .unwrap_or_default()
            .iter()
            .copied()
            .filter(|&mark| {
                table
                    .properties_at(mark)
                    .is_some_and(|properties| properties.table_depth() == depth)
            })
            .collect();
        let style_rows = row_ends
            .iter()
            .map(|&index| table.format_at(index).properties.table_properties.as_ref())
            .collect::<Option<Vec<_>>>()
            .map(StyleRows::new);
        let span = Arc::new(TableSpan {
            depth,
            start,
            end,
            row_ends,
            cell_marks,
            style_rows,
        });
        if member && let Ok(mut cache) = self.table_span.lock() {
            *cache = Some(Arc::clone(&span));
        }
        span
    }

    fn table_text_context(
        &self,
        cp: u32,
        properties: &ParagraphProperties,
    ) -> Option<TableTextContext> {
        // Grouping uses the derived depth, so a Word 97 table paragraph
        // (`sprmPFInTable` without `sprmPItap`) is at depth 1.
        let depth = properties.table_depth();
        if depth == 0 {
            return None;
        }
        let table = self.pap_bin_table?;
        let runs = table.spans();
        let current = runs
            .partition_point(|run| run.start_cp <= cp)
            .checked_sub(1)?;
        if cp >= runs.get(current)?.end_cp {
            return None;
        }

        let span = self.table_span(table, current, depth);
        let (table_start, row_ends) = (span.start, &span.row_ends);
        let row_position = row_ends.partition_point(|&index| index < current);
        let row_end_index = *row_ends.get(row_position)?;
        let row_properties = table
            .format_at(row_end_index)
            .properties
            .table_properties
            .as_ref()?;
        let style_index = row_properties.table_style_index?;

        let row_start_cp = row_position
            .checked_sub(1)
            .map_or(runs[table_start].start_cp, |previous| {
                runs[row_ends[previous]].end_cp
            });
        // The cell index counts this depth's cell marks between the row's
        // start and this paragraph.
        let cell_index = span
            .cell_marks
            .partition_point(|&mark| mark < cp)
            .saturating_sub(span.cell_marks.partition_point(|&mark| mark < row_start_cp));
        let conditions =
            matching_table_style_conditions(span.style_rows.as_ref()?, row_position, cell_index);

        Some(TableTextContext {
            style_index,
            conditions,
        })
    }

    fn style_chpx(&self, index: Option<u16>) -> Result<Arc<[u8]>> {
        let Some((sheet, index)) = self.stylesheet.zip(index) else {
            return Ok(Arc::default());
        };
        let mut last = self
            .paragraph_style
            .lock()
            .unwrap_or_else(std::sync::PoisonError::into_inner);
        if let Some((cached, bytes)) = &*last
            && *cached == index
        {
            return Ok(Arc::clone(bytes));
        }
        let bytes: Arc<[u8]> = sheet.resolve_paragraph_style_sprms(index)?.2.into();
        *last = Some((index, Arc::clone(&bytes)));
        Ok(bytes)
    }

    /// Extract character runs (formatted text segments) within a paragraph.
    fn extract_runs(
        &self,
        para_start: u32,
        para_end: u32,
        paragraph_style_index: Option<u16>,
        table_style_chpx: &[u8],
    ) -> Result<Vec<SharedRun>> {
        let mut runs = Vec::new();
        let paragraph_style_chpx = self.style_chpx(paragraph_style_index)?;

        if let Some(chp_bin_table) = self.chp_bin_table {
            // Get runs that overlap with this paragraph
            let overlapping_runs = chp_bin_table.stored_runs_in_range(para_start, para_end);

            for run in overlapping_runs {
                // Calculate actual run boundaries within paragraph
                let actual_start = run.start_cp.max(para_start);
                let actual_end = run.end_cp.min(para_end);

                if actual_start >= actual_end {
                    continue;
                }

                // Extract run text
                let run_text = self.extract_text_range(actual_start, actual_end);

                // Skip empty runs
                if run_text.is_empty() {
                    continue;
                }

                let format =
                    run.cascaded(self.stylesheet, table_style_chpx, &paragraph_style_chpx)?;
                Self::push_run(
                    &mut runs,
                    SharedRun {
                        text: run_text,
                        inline: if run.project_inline {
                            let projected = resolve_character_group(
                                self.stylesheet,
                                table_style_chpx,
                                &paragraph_style_chpx,
                                &run.properties,
                                &run.direct_grpprl,
                                &mut CharacterSource::default(),
                                true,
                            )?;
                            (projected != *format.properties).then(|| Arc::new(projected))
                        } else {
                            None
                        },
                        properties: format.properties,
                        source: RunSources::One(format.source),
                        range: CpRange {
                            start: actual_start,
                            end: actual_end,
                        },
                    },
                );
            }
        }

        // If no runs found, return the whole paragraph as one run
        if runs.is_empty() {
            let para_text = self.extract_text_range(para_start, para_end);
            if !para_text.is_empty()
                && let Some(range) = CpRange::new(para_start, para_end)
            {
                let mut source = CharacterSource::default();
                let properties = cascade_character_properties_with_table(
                    self.stylesheet,
                    table_style_chpx,
                    &paragraph_style_chpx,
                    &CharacterProperties::default(),
                    &[],
                    &mut source,
                )?;
                runs.push(SharedRun {
                    text: para_text,
                    properties: Arc::new(properties),
                    source: RunSources::One(source),
                    inline: None,
                    range,
                });
            }
        }

        Ok(runs)
    }

    /// Merge neighboring runs only when all properties agree, including
    /// revision and object metadata.
    fn push_run(runs: &mut Vec<SharedRun>, run: SharedRun) {
        if let Some(previous) = runs.last_mut()
            && previous.inline.as_ref().unwrap_or(&previous.properties)
                == run.inline.as_ref().unwrap_or(&run.properties)
        {
            for &span in run.source.spans() {
                previous.source.append(span);
            }
            previous.text.push_str(&run.text);
            previous.range = previous.range.cover(run.range);
        } else {
            runs.push(run);
        }
    }
}

impl CharacterFormat {
    fn cascaded(
        &self,
        stylesheet: Option<&StyleSheet>,
        table: &[u8],
        paragraph: &Arc<[u8]>,
    ) -> Result<ResolvedCharacterFormat> {
        // With no direct style switch the bytes of the two style layers
        // completely determine the result. Cache one ordinary paragraph
        // style per direct format. Table conditions use their own cascade.
        // Keep long inherited groups transient when many distinct CHPX runs
        // select different paragraph styles in succession.
        const MAX_CACHED_STYLE_BYTES: usize = 128;
        let cacheable =
            table.is_empty() && self.direct_only && paragraph.len() <= MAX_CACHED_STYLE_BYTES;
        if cacheable {
            if paragraph.is_empty() {
                return Ok(ResolvedCharacterFormat {
                    properties: Arc::clone(&self.properties),
                    source: self.source,
                });
            }
            if let Some((bytes, resolved)) = self.styled.get()
                && (Arc::ptr_eq(bytes, paragraph) || bytes.as_ref() == paragraph.as_ref())
            {
                return Ok(resolved.clone());
            }
        }
        let mut source = self.source;
        let properties = cascade_character_properties_with_table(
            stylesheet,
            table,
            paragraph,
            &self.properties,
            &self.direct_grpprl,
            &mut source,
        )?;
        let resolved = ResolvedCharacterFormat {
            properties: Arc::new(properties),
            source,
        };
        if cacheable && self.styled.get().is_none() {
            let _ = self.styled.set((Arc::clone(paragraph), resolved.clone()));
        }
        Ok(resolved)
    }
}

/// Keep the table structure of `direct`, the paragraph's properties from its
/// own PAPX, on `styled`, the same paragraph after a table-style cascade.
fn keep_table_structure(direct: &ParagraphProperties, styled: &mut ParagraphProperties) {
    styled.in_table = direct.in_table;
    styled.table_nesting_level = direct.table_nesting_level;
    styled.is_table_row_end = direct.is_table_row_end;
    styled.inner_table_cell = direct.inner_table_cell;
    styled.inner_table_row_end = direct.inner_table_row_end;
}

impl<'a> ParagraphCursor<'a> {
    fn new(extractor: ParagraphExtractor<'a>) -> Self {
        let (doc_start_cp, doc_end_cp) = extractor.bounds();
        let cp_count = extractor.text_ranges.units;
        let first = usize::try_from(doc_start_cp)
            .unwrap_or(usize::MAX)
            .min(cp_count);
        let first_byte = extractor.text_ranges.offset(first);
        let first_cp = if first > 0
            && first < cp_count
            && extractor.text_ranges.offset(first - 1) == first_byte
        {
            first - 1
        } else {
            first
        };
        Self {
            extractor,
            byte_offset: first_byte,
            current_cp: first_cp as u32,
            doc_start_cp,
            doc_end_cp,
            paragraph_start: doc_start_cp,
            finished: false,
            emitted: false,
        }
    }

    /// Decode the next paragraph in this story range.
    pub(crate) fn next(&mut self) -> Result<Option<SharedParagraph>> {
        if self.finished {
            return Ok(None);
        }
        while self.byte_offset < self.extractor.text.len() {
            let character = self.extractor.text[self.byte_offset..]
                .chars()
                .next()
                .ok_or_else(|| {
                    crate::package::Error::Corrupted(
                        "DOC text cursor lost its UTF-8 boundary".into(),
                    )
                })?;
            self.byte_offset += character.len_utf8();
            let next_cp = self.current_cp.saturating_add(character.len_utf16() as u32);
            if next_cp <= self.doc_start_cp {
                self.current_cp = next_cp;
                continue;
            }
            if self.current_cp >= self.doc_end_cp {
                break;
            }
            if self.extractor.is_paragraph_mark(character, next_cp) && next_cp <= self.doc_end_cp {
                self.current_cp = next_cp;
                if self.paragraph_start < next_cp {
                    let start = self.paragraph_start;
                    self.paragraph_start = next_cp;
                    self.emitted = true;
                    return self.extractor.extract_span(start, next_cp).map(Some);
                }
                self.paragraph_start = next_cp;
                continue;
            }
            self.current_cp = next_cp;
        }

        let paragraph_end = self.current_cp.min(self.doc_end_cp);
        if self.paragraph_start < paragraph_end {
            let start = self.paragraph_start;
            self.paragraph_start = paragraph_end;
            self.finished = true;
            self.emitted = true;
            return self.extractor.extract_span(start, paragraph_end).map(Some);
        }
        self.finished = true;
        if !self.emitted && self.extractor.has_fallback_paragraph() {
            self.emitted = true;
            return self.extractor.extract_fallback().map(Some);
        }
        Ok(None)
    }
}

#[cfg(test)]
pub(crate) fn cascade_character_properties(
    stylesheet: Option<&StyleSheet>,
    paragraph_style_chpx: &[u8],
    direct_properties: &CharacterProperties,
    direct_grpprl: &[u8],
) -> Result<CharacterProperties> {
    cascade_character_properties_with_table(
        stylesheet,
        &[],
        paragraph_style_chpx,
        direct_properties,
        direct_grpprl,
        &mut CharacterSource::default(),
    )
}

pub(crate) fn cascade_character_properties_with_table(
    stylesheet: Option<&StyleSheet>,
    table_style_chpx: &[u8],
    paragraph_style_chpx: &[u8],
    direct_properties: &CharacterProperties,
    direct_grpprl: &[u8],
    source: &mut CharacterSource,
) -> Result<CharacterProperties> {
    resolve_character_group(
        stylesheet,
        table_style_chpx,
        paragraph_style_chpx,
        direct_properties,
        direct_grpprl,
        source,
        false,
    )
}

// Inline text has always applied toggles in order and started a fresh
// character record at sprmCPlain. Preserve that projection for addressing
// and Markdown, separately from the style-relative values used for edits.
fn resolve_character_group(
    stylesheet: Option<&StyleSheet>,
    table_style_chpx: &[u8],
    paragraph_style_chpx: &[u8],
    direct_properties: &CharacterProperties,
    direct_grpprl: &[u8],
    source: &mut CharacterSource,
    inline: bool,
) -> Result<CharacterProperties> {
    if !inline
        && stylesheet.is_none()
        && table_style_chpx.is_empty()
        && paragraph_style_chpx.is_empty()
    {
        return Ok(direct_properties.clone());
    }
    // These style and CHPX bytes were already decoded at open by the
    // stylesheet and CHPX bin-table parses, which recorded any operand
    // repair in the document report; this lazy cascade applies the same
    // repairs without recording them a second time.
    let mut repairs = crate::leniency::ToleranceReport::default();
    let mut inherited = CharacterLayer::default();
    let (mut paragraph_baseline, mut baseline_source, _) =
        CharacterProperties::decode_layer(table_style_chpx, &mut repairs, &mut inherited)?;
    for sprm in Grpprl::parse(paragraph_style_chpx)?.iter() {
        CharacterProperties::apply_sprm(
            &mut paragraph_baseline,
            &mut baseline_source,
            &mut inherited,
            &sprm,
            &mut repairs,
        )?;
    }
    let mut layer = CharacterLayer {
        paragraph: Some((&paragraph_baseline, baseline_source)),
        office: OfficeToggles::run(inherited.office),
        ..Default::default()
    };
    if inline {
        layer.paragraph = None;
    } else {
        layer.select_style(&paragraph_baseline);
    }
    let mut current = paragraph_baseline.clone();
    *source = baseline_source;
    let sprms = Grpprl::parse(direct_grpprl)?;
    for sprm in sprms.iter() {
        if get_sprm_type(sprm.opcode) != 2 {
            continue;
        }
        if sprm.opcode == SPRM_C_ISTD {
            let requested = sprm.operand_word().ok_or_else(|| {
                super::super::package::Error::Corrupted(
                    "sprmCIstd is missing its style index".to_string(),
                )
            })?;
            let (resolved, style_chpx) = stylesheet
                .map(|styles| styles.resolve_character_style_sprms(requested))
                .transpose()?
                .unwrap_or_default();
            let mut styled = paragraph_baseline.clone();
            *source = baseline_source;
            let mut character_style = CharacterLayer::default();
            for style_sprm in Grpprl::parse(&style_chpx)?.iter() {
                CharacterProperties::apply_sprm(
                    &mut styled,
                    source,
                    &mut character_style,
                    &style_sprm,
                    &mut repairs,
                )?;
            }
            if resolved.is_none() {
                character_style.office.unsupported();
            }
            layer.office.select(character_style.office);
            styled.style_index = Some(requested);
            styled.preserve_style_state(&mut current);
            if !inline {
                layer.select_style(&styled);
            }
            layer.direct.insert(FormatChecks::STYLE);
            current = styled;
        } else if inline && sprm.opcode == crate::sprm_operations::SPRM_C_PLAIN {
            current = CharacterProperties {
                is_spec: current.is_spec,
                ..Default::default()
            };
        } else {
            CharacterProperties::apply_sprm(&mut current, source, &mut layer, &sprm, &mut repairs)?;
        }
    }
    layer.finish(&current, source);
    Ok(current)
}

#[cfg(test)]
mod tests {
    use super::super::pap::Justification;
    use super::super::tap::{TableLook, TableLookFlags, TableProperties, TableStyleDefaults};
    use super::*;
    use crate::sprm_operations::{SPRM_C_F_BOLD, SPRM_C_F_ITALIC};

    #[test]
    fn repeated_direct_chpx_shares_only_matching_paragraph_style_results() {
        let format = CharacterFormat {
            direct_only: true,
            ..Default::default()
        };
        let bold: Arc<[u8]> = [0x35, 0x08, 1].into();
        let italic: Arc<[u8]> = [0x36, 0x08, 1].into();
        let first = format.cascaded(None, &[], &bold).unwrap();
        let again = format.cascaded(None, &[], &bold).unwrap();
        assert!(Arc::ptr_eq(&first.properties, &again.properties));
        assert_eq!(first.properties.is_bold, Some(true));
        let other = format.cascaded(None, &[], &italic).unwrap();
        assert_eq!(other.properties.is_italic, Some(true));
        assert_eq!(other.properties.is_bold, None);
        let table = format.cascaded(None, &italic, &bold).unwrap();
        assert_eq!(
            (table.properties.is_bold, table.properties.is_italic),
            (Some(true), Some(true))
        );
    }

    #[test]
    fn consolidation_preserves_non_visual_character_metadata_boundaries() {
        let inserted = CharacterProperties {
            is_revision_inserted: Some(true),
            revision_author_index: Some(1),
            ..CharacterProperties::default()
        };
        let deleted = CharacterProperties {
            is_revision_deleted: Some(true),
            deletion_author_index: Some(2),
            ..CharacterProperties::default()
        };

        let run = |text: &str, properties: &CharacterProperties, start: u32| SharedRun {
            text: text.to_string(),
            properties: Arc::new(properties.clone()),
            source: RunSources::default(),
            inline: None,
            range: CpRange::new(start, start + text.len() as u32).unwrap(),
        };
        let consolidate = |source: Vec<SharedRun>| {
            let mut runs = Vec::new();
            for run in source {
                ParagraphExtractor::push_run(&mut runs, run);
            }
            runs
        };
        let runs = consolidate(vec![
            run("inserted ", &inserted, 0),
            run("deleted", &deleted, 9),
        ]);

        assert_eq!(runs.len(), 2);
        assert_eq!(runs[0], run("inserted ", &inserted, 0));
        assert_eq!(runs[1], run("deleted", &deleted, 9));

        // Equal formatting merges, and the merged range covers both runs.
        let merged = consolidate(vec![
            run("ab", &inserted, 3),
            run("", &inserted, 5),
            run("cd", &inserted, 5),
        ]);
        assert_eq!(merged, [run("abcd", &inserted, 3)]);
    }

    #[test]
    fn cell_and_row_marks_form_structural_paragraph_boundaries() {
        let extractor =
            ParagraphExtractor::new(Arc::new("Cell\u{7}\u{7}".to_string()), None, None).unwrap();
        let paragraphs = extractor.extract_paragraphs().unwrap();
        assert_eq!(paragraphs.len(), 2);
        assert_eq!(paragraphs[0].text, "Cell");
        assert!(paragraphs[0].properties.is_table_cell_end);
        assert_eq!(paragraphs[0].range, CpRange::new(0, 5));
        assert!(paragraphs[0].marked);
        assert_eq!(paragraphs[1].text, "");
        assert!(paragraphs[1].properties.is_table_cell_end);
        assert_eq!(paragraphs[1].range, CpRange::new(5, 6));
    }

    #[test]
    fn ordinal_extraction_matches_enumeration_without_materializing_neighbors() {
        let text = Arc::new("first\rsecond 😀\rthird".to_string());
        let ranges = Arc::new(ParagraphExtractor::build_text_ranges(&text));
        let extractor = ParagraphExtractor::new_with_range_and_stylesheet_and_shared_ranges(
            Arc::clone(&text),
            ranges,
            None,
            None,
            (0, 20),
            None,
        )
        .unwrap();
        let all = extractor.extract_paragraphs().unwrap();

        for (position, expected) in all.iter().enumerate() {
            let (actual, available) = extractor.extract_paragraph_at(position).unwrap();
            let actual =
                extractor.owned_paragraph(actual.expect("enumerated paragraph must be selectable"));
            assert_eq!(available, 0);
            assert_eq!(actual.text, expected.text);
            assert_eq!(
                format!("{:?}", actual.properties),
                format!("{:?}", expected.properties)
            );
            assert_eq!(actual.runs, expected.runs);
            assert_eq!(actual.range, expected.range);
        }

        let (missing, available) = extractor.extract_paragraph_at(all.len()).unwrap();
        assert!(missing.is_none());
        assert_eq!(available, all.len());
    }

    #[test]
    fn shared_ranges_preserve_structural_and_rich_text_results() {
        let text = Arc::new("bold\rCell\u{7}".to_string());
        let ranges = Arc::new(ParagraphExtractor::build_text_ranges(&text));
        let extractor = ParagraphExtractor::new_with_range_and_stylesheet_and_shared_ranges(
            Arc::clone(&text),
            ranges,
            None,
            None,
            (0, 10),
            None,
        )
        .unwrap();
        let paragraphs = extractor.extract_paragraphs().unwrap();

        assert_eq!(paragraphs.len(), 2);
        assert_eq!(paragraphs[0].text, "bold");
        assert_eq!(paragraphs[1].text, "Cell");
        assert!(paragraphs[1].properties.is_table_cell_end);
        assert_eq!(paragraphs[0].runs[0].text, "bold");
        assert_eq!(paragraphs[0].runs[0].range, CpRange::new(0, 4).unwrap());
    }

    #[test]
    fn ordinal_extraction_preserves_unmarked_text_fallback() {
        let text = Arc::new("unmarked text".to_string());
        let ranges = Arc::new(ParagraphExtractor::build_text_ranges(&text));
        let extractor = ParagraphExtractor::new_with_range_and_stylesheet_and_shared_ranges(
            text,
            ranges,
            None,
            None,
            (0, 13),
            None,
        )
        .unwrap();

        let (first, available) = extractor.extract_paragraph_at(0).unwrap();
        assert_eq!(available, 0);
        let first = extractor.owned_paragraph(first.unwrap());
        assert_eq!(first.text, "unmarked text");
        // Trailing text without a mark is a paragraph that ends at the text.
        assert_eq!(first.range, CpRange::new(0, 13));
        assert!(!first.marked);
        let (missing, available) = extractor.extract_paragraph_at(1).unwrap();
        assert!(missing.is_none());
        assert_eq!(available, 1);
    }

    #[test]
    fn paragraph_count_matches_extraction_without_parsing_runs() {
        let text = "first\rsecond 😀\rCell\u{7}\u{7}tail";
        let extractor = ParagraphExtractor::new(Arc::new(text.to_owned()), None, None).unwrap();
        let utf16_len = text.encode_utf16().count() as u32;
        let ranges = [
            (0, utf16_len),
            (0, 6),
            (6, utf16_len),
            (7, 17),
            (17, utf16_len),
            (utf16_len, utf16_len),
            (utf16_len + 1, utf16_len + 2),
            (utf16_len + 2, utf16_len + 1),
        ];

        for range in ranges {
            let ranged =
                ParagraphExtractor::new_with_range(Arc::new(text.to_owned()), None, None, range)
                    .unwrap();
            assert_eq!(
                ParagraphExtractor::count_paragraphs_in_range(text, range),
                ranged.extract_paragraphs().unwrap().len(),
                "paragraph count mismatch for range {range:?}"
            );
        }

        assert_eq!(
            ParagraphExtractor::count_paragraphs_in_range(text, (0, utf16_len)),
            extractor.extract_paragraphs().unwrap().len()
        );

        let terminated = "first\r";
        let terminated_extractor =
            ParagraphExtractor::new(Arc::new(terminated.to_owned()), None, None).unwrap();
        let overlarge_range = (0, terminated.encode_utf16().count() as u32 + 5);
        assert_eq!(
            ParagraphExtractor::count_paragraphs_in_range(terminated, overlarge_range),
            terminated_extractor.extract_paragraphs().unwrap().len()
        );
    }

    #[test]
    fn cascades_table_character_defaults_before_paragraph_and_direct_properties() {
        let table = [SPRM_C_F_BOLD.to_le_bytes().as_slice(), &[1]].concat();
        let paragraph = [SPRM_C_F_ITALIC.to_le_bytes().as_slice(), &[1]].concat();
        let direct_grpprl = [SPRM_C_F_BOLD.to_le_bytes().as_slice(), &[0]].concat();
        let direct = CharacterProperties::from_sprm(&direct_grpprl).unwrap();

        let properties = cascade_character_properties_with_table(
            None,
            &table,
            &paragraph,
            &direct,
            &direct_grpprl,
            &mut CharacterSource::default(),
        )
        .unwrap();
        assert_eq!(properties.is_bold, Some(false));
        assert_eq!(properties.is_italic, Some(true));
    }

    #[test]
    fn selects_table_text_conditions_in_specified_precedence() {
        fn cell_properties() -> ParagraphProperties {
            ParagraphProperties {
                in_table: true,
                table_nesting_level: 1,
                ..ParagraphProperties::default()
            }
        }

        fn row_end_properties() -> ParagraphProperties {
            let table = TableProperties {
                cell_count: 2,
                style_defaults: TableStyleDefaults {
                    horizontal_band_size: Some(1),
                    vertical_band_size: Some(1),
                    ..TableStyleDefaults::default()
                },
                table_style_index: Some(15),
                table_look: Some(TableLook {
                    autoformat_index: -1,
                    flags: TableLookFlags::HEADER_ROW
                        | TableLookFlags::LAST_ROW
                        | TableLookFlags::HEADER_COLUMN
                        | TableLookFlags::LAST_COLUMN,
                }),
                ..TableProperties::default()
            };
            ParagraphProperties {
                in_table: true,
                is_table_row_end: true,
                table_nesting_level: 1,
                table_properties: Some(table),
                ..ParagraphProperties::default()
            }
        }

        fn run(start_cp: u32, end_cp: u32, properties: ParagraphProperties) -> ParagraphRun {
            ParagraphRun {
                start_cp,
                end_cp,
                properties,
                direct_grpprl: Vec::new(),
                initial_style_index: None,
                paragraph_height: None,
                unread: false,
            }
        }

        let table = PapBinTable::from_runs_for_test(vec![
            run(0, 2, cell_properties()),
            run(2, 4, cell_properties()),
            run(4, 5, row_end_properties()),
            run(5, 7, cell_properties()),
            run(7, 9, cell_properties()),
            run(9, 10, row_end_properties()),
        ]);
        let extractor = ParagraphExtractor::new(
            Arc::new("a\u{7}b\u{7}\u{7}c\u{7}d\u{7}\u{7}".to_string()),
            Some(&table),
            None,
        )
        .unwrap();

        let top_left = extractor
            .table_text_context(0, table.properties_at(0).unwrap())
            .unwrap();
        assert_eq!(top_left.style_index, 15);
        assert_eq!(
            top_left.conditions,
            [
                TableStyleCondition::FirstColumn,
                TableStyleCondition::HeaderRow,
                TableStyleCondition::TopLeftCell,
            ]
        );
        let top_right = extractor
            .table_text_context(2, table.properties_at(2).unwrap())
            .unwrap();
        assert_eq!(
            top_right.conditions,
            [
                TableStyleCondition::LastColumn,
                TableStyleCondition::HeaderRow,
                TableStyleCondition::TopRightCell,
            ]
        );
        let bottom_left = extractor
            .table_text_context(5, table.properties_at(5).unwrap())
            .unwrap();
        assert_eq!(
            bottom_left.conditions,
            [
                TableStyleCondition::FirstColumn,
                TableStyleCondition::FooterRow,
                TableStyleCondition::BottomLeftCell,
            ]
        );

        let mut no_look_end = row_end_properties();
        no_look_end.table_properties.as_mut().unwrap().table_look = None;
        let no_look_table = PapBinTable::from_runs_for_test(vec![
            run(0, 2, cell_properties()),
            run(2, 3, no_look_end),
        ]);
        let no_look_extractor = ParagraphExtractor::new(
            Arc::new("a\u{7}\u{7}".to_string()),
            Some(&no_look_table),
            None,
        )
        .unwrap();
        let context = no_look_extractor
            .table_text_context(0, no_look_table.properties_at(0).unwrap())
            .unwrap();
        assert_eq!(context.style_index, 15);
        assert!(context.conditions.is_empty());
    }

    #[test]
    fn long_tables_resolve_each_paragraph_without_rescanning_the_table() {
        // Every paragraph of a table used to rescan the table's runs and its
        // row's text, which made a long table quadratic: a real 850 KB
        // document took over 30 seconds. Both shapes below finish at once.
        fn properties(row_end: bool, cell_count: usize) -> ParagraphProperties {
            ParagraphProperties {
                in_table: true,
                is_table_row_end: row_end,
                table_nesting_level: 1,
                table_properties: row_end.then(|| TableProperties {
                    cell_count,
                    style_defaults: TableStyleDefaults {
                        horizontal_band_size: Some(1),
                        ..TableStyleDefaults::default()
                    },
                    table_style_index: Some(3),
                    table_look: Some(TableLook {
                        autoformat_index: -1,
                        flags: TableLookFlags::HEADER_ROW
                            | TableLookFlags::LAST_ROW
                            | TableLookFlags::HEADER_COLUMN,
                    }),
                    ..TableProperties::default()
                }),
                ..ParagraphProperties::default()
            }
        }
        fn run(start_cp: u32, end_cp: u32, properties: ParagraphProperties) -> ParagraphRun {
            ParagraphRun {
                start_cp,
                end_cp,
                properties,
                direct_grpprl: Vec::new(),
                initial_style_index: None,
                paragraph_height: None,
                unread: false,
            }
        }

        const COUNT: u32 = 20_000;

        // Many one-cell rows: "x<cell><row end>" each.
        let mut runs = Vec::new();
        for row in 0..COUNT {
            runs.push(run(row * 3, row * 3 + 2, properties(false, 1)));
            runs.push(run(row * 3 + 2, row * 3 + 3, properties(true, 1)));
        }
        let rows = PapBinTable::from_runs_for_test(runs);
        let text = Arc::new("x\u{7}\u{7}".repeat(COUNT as usize));
        let extractor = ParagraphExtractor::new(text, Some(&rows), None).unwrap();
        let mut conditions = Vec::new();
        for row in 0..COUNT {
            let cp = row * 3;
            let context = extractor
                .table_text_context(cp, rows.properties_at(cp).unwrap())
                .unwrap();
            conditions.push(context.conditions);
        }
        assert_eq!(
            conditions[0],
            [
                TableStyleCondition::FirstColumn,
                TableStyleCondition::HeaderRow,
                TableStyleCondition::TopLeftCell,
            ]
        );
        assert_eq!(
            conditions[1],
            [
                TableStyleCondition::OddRowBand,
                TableStyleCondition::FirstColumn
            ]
        );
        assert_eq!(
            conditions[2],
            [
                TableStyleCondition::EvenRowBand,
                TableStyleCondition::FirstColumn
            ]
        );
        assert_eq!(
            conditions[COUNT as usize - 1],
            [
                TableStyleCondition::FirstColumn,
                TableStyleCondition::FooterRow,
                TableStyleCondition::BottomLeftCell,
            ]
        );

        // One row of many cells: "x<cell>" each, then the row end.
        let cells = COUNT as usize;
        let mut runs = (0..COUNT)
            .map(|cell| run(cell * 2, cell * 2 + 2, properties(false, cells)))
            .collect::<Vec<_>>();
        runs.push(run(COUNT * 2, COUNT * 2 + 1, properties(true, cells)));
        let row = PapBinTable::from_runs_for_test(runs);
        let text = Arc::new(format!("{}\u{7}", "x\u{7}".repeat(cells)));
        let extractor = ParagraphExtractor::new(text, Some(&row), None).unwrap();
        for cell in 0..COUNT {
            let cp = cell * 2;
            let context = extractor
                .table_text_context(cp, row.properties_at(cp).unwrap())
                .unwrap();
            let first = cell == 0;
            assert_eq!(
                context
                    .conditions
                    .contains(&TableStyleCondition::FirstColumn),
                first,
                "cell {cell}"
            );
        }
    }

    fn aligned(
        start_cp: u32,
        end_cp: u32,
        justification: Justification,
        unread: bool,
    ) -> ParagraphRun {
        ParagraphRun {
            start_cp,
            end_cp,
            properties: ParagraphProperties {
                justification,
                ..ParagraphProperties::default()
            },
            direct_grpprl: Vec::new(),
            initial_style_index: None,
            paragraph_height: None,
            unread,
        }
    }

    fn justification_of(
        text: &str,
        runs: Vec<ParagraphRun>,
        start: u32,
        end: u32,
    ) -> Justification {
        let table = PapBinTable::from_runs_for_test(runs);
        let extractor =
            ParagraphExtractor::new(Arc::new(text.to_string()), Some(&table), None).unwrap();
        extractor
            .extract_span(start, end)
            .unwrap()
            .properties
            .justification
    }

    #[test]
    fn a_paragraph_takes_the_properties_of_its_mark() {
        // Fast-saved: the text "ab" and its mark lie in runs of their own.
        let runs = vec![
            aligned(0, 2, Justification::Left, false),
            aligned(2, 3, Justification::Center, false),
        ];
        assert_eq!(justification_of("ab\r", runs, 0, 3), Justification::Center);
        // A mark whose PAPX could not be read leaves the first character's.
        let runs = vec![
            aligned(0, 2, Justification::Right, false),
            aligned(2, 3, Justification::Left, true),
        ];
        assert_eq!(justification_of("ab\r", runs, 0, 3), Justification::Right);
    }

    #[test]
    fn a_paragraph_joined_across_a_section_mark_takes_its_first_parts_properties() {
        // "a" ends at a section mark that ends its run, then "b" and its mark.
        let runs = vec![
            aligned(0, 2, Justification::Center, false),
            aligned(2, 4, Justification::Right, false),
        ];
        assert_eq!(
            justification_of("a\u{c}b\r", runs, 0, 4),
            Justification::Center
        );
        // A section mark alone at the start leaves the following part's.
        let runs = vec![
            aligned(0, 1, Justification::Center, false),
            aligned(1, 3, Justification::Right, false),
        ];
        assert_eq!(
            justification_of("\u{c}b\r", runs, 0, 3),
            Justification::Right
        );
        // A page break inside a run does not end a part.
        let runs = vec![aligned(0, 4, Justification::Right, false)];
        assert_eq!(
            justification_of("a\u{c}b\r", runs, 0, 4),
            Justification::Right
        );
    }
}
