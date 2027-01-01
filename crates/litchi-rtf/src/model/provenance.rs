//! Exact source provenance of retained destination text stories.
//!
//! The parser records, for every top-level table cell, header/footer
//! paragraph, footnote/endnote body and comment body, the source byte range
//! of the tokens that produced its text and the offset of the control or
//! group delimiter that terminates it.  Destination text edits use these ranges to splice
//! replacement text into the retained source instead of reserializing the
//! whole document, so untouched content stays byte-identical.
//!
//! Provenance is advisory: an editor must still validate the located bytes
//! and reparse the candidate before publication.

use std::ops::Range;

pub(crate) mod grid;
pub(crate) mod object;
pub(crate) mod search;
pub(crate) mod section;
pub(crate) mod visibility;

/// Source bytes that produced one retained destination text story.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub(crate) struct StorySource {
    /// Byte range from the first text-producing token through the last one.
    pub(crate) text: Option<Range<usize>>,
    /// Byte offset of the control word or closing brace that ends the story.
    pub(crate) terminator: Option<usize>,
}

/// Text span and the tokens from the row reset up to its closing mark.
#[derive(Debug, Clone)]
pub(crate) struct InnerRow {
    pub(crate) cells: Vec<StorySource>,
    pub(crate) definition: Range<usize>,
}

/// The source of one contiguous stretch of header, footer or note text.
/// Pictures, fields and formatting controls occupy the spaces between runs.
#[derive(Debug, Clone)]
pub(crate) struct StoryRun {
    pub(crate) range: Range<usize>,
    pub(crate) chars: usize,
    pub(crate) delimiter: bool,
    pub(crate) hidden: bool,
    pub(crate) tracked: bool,
    pub(crate) line: bool,
    pub(crate) before_table: bool,
}

/// Outer table-cell coordinate: table, row and cell positions.
pub(crate) type CellKey = (usize, usize, usize);

/// Header/footer paragraph coordinate: section, header/footer position within
/// the section, and paragraph position within the header/footer.
pub(crate) type StoryParagraphKey = (usize, usize, usize);

/// The lexer token of an inline picture and its UTF-8 body anchor.
#[derive(Debug, Clone)]
pub(crate) struct InlinePicture {
    pub(crate) index: usize,
    pub(crate) offset: usize,
    pub(crate) token: usize,
    pub(crate) wrapper: Option<crate::PictureCompatibilityKind>,
}

/// Position and ownership captured when a top-level row opens. The number of
/// preceding body paragraphs is updated at the first cell. A grid can
/// contain rows from several stories. Only a pure body grid can replay.
#[derive(Debug, Clone, Copy)]
pub(crate) struct TableSource {
    /// The first body row. Other stories already retain their own text.
    pub(crate) offset: Option<usize>,
    pub(crate) body: Option<usize>,
    pub(crate) separator: Option<usize>,
    /// Text or a manual break before the row definition belongs to the first cell,
    /// but its source is disjoint from the rest of that cell's text.
    pub(crate) leading_text: Option<LeadingText>,
    /// Cached field immediately before the first row definition.
    pub(crate) leading_field: Option<usize>,
}

#[derive(Debug, Clone, Copy)]
pub(crate) struct LeadingText {
    pub(crate) token: usize,
    pub(crate) end: usize,
    pub(crate) separates_tables: bool,
}

impl LeadingText {
    pub(crate) fn span(self, spans: &[Range<usize>]) -> Option<Range<usize>> {
        Some(spans.get(self.token)?.start..spans.get(self.end.checked_sub(1)?)?.end)
    }

    /// Keep adjacent tables distinct when moving or replacing the break.
    pub(crate) fn replacement(self) -> Vec<u8> {
        if self.separates_tables {
            br"{\pard\v\par }".to_vec()
        } else {
            Vec::new()
        }
    }
}

/// A deleted mark has no visible paragraph path. A mark after an inline
/// object stays inside its paragraph, while an empty separator stays put.
#[derive(Debug, Clone, Copy)]
pub(crate) struct DeletedMark {
    pub(crate) token: usize,
    pub(crate) joins_object: bool,
}

/// How a deleted mark inherited the preceding row's table membership.
#[derive(Debug, Clone, Copy)]
pub(crate) enum RowMark {
    /// Byte offset in the transport that needs an explicit paragraph reset.
    Body(usize),
    /// Token of the paragraph mark at the start of the next row.
    Cell(usize),
}

/// Source provenance for every retained destination text story.
///
/// Entries are appended in parse order, which is also ascending key order, so
/// lookups binary-search without an index.
#[derive(Debug, Clone, Default)]
pub(crate) struct TextProvenance {
    pub(crate) tracking: Option<Box<crate::review::changes::Tracking>>,
    pub(crate) search: Option<Box<search::Capture>>,
    pub(crate) deleted_equations: usize,
    pub(crate) forms: Vec<FormSource>,
    pub(crate) objects: Vec<object::Source>,
    pub(crate) object_overflow: bool,
    pub(crate) equations: Vec<crate::math::Equation>,
    /// Local targets of fields embedded in another field's instruction.
    pub(crate) nested_targets: Vec<String>,
    pub(crate) links: Vec<LinkSpan>,
    pub(crate) link_ranges: Vec<LinkRange>,
    pub(crate) link_omissions: std::collections::BTreeSet<Box<str>>,
    /// Explicit horizontal margin controls, independently of parser defaults.
    pub(crate) document_margins: u8,
    pub(crate) section_geometry: Vec<u8>,
    pub(crate) section_inheritance: Vec<u16>,
    pub(crate) story_runs: Vec<StoryRun>,
    pub(crate) story_pictures: usize,
    pub(crate) placements: Option<Box<crate::picture::Placements>>,
    pub(crate) story_rows: usize,
    pub(crate) story_tables: Vec<(usize, usize)>,
    /// Editable text of paragraphs whose export view also includes cells.
    pub(crate) header_text: Vec<(StoryParagraphKey, String)>,
    /// Only notes with tables need a second text view for paragraph editing.
    pub(crate) note_paragraphs: Vec<(usize, String)>,
    cells: Vec<(CellKey, StorySource)>,
    pub(crate) grid: Option<Box<grid::Grid>>,
    header_footer_paragraphs: Vec<(StoryParagraphKey, StorySource)>,
    notes: Vec<(usize, StorySource)>,
    annotations: Vec<(usize, StorySource)>,
    /// Non-default character format at each field opening, indexed in completion order.
    pub(crate) field_formats: std::collections::BTreeMap<usize, crate::Formatting>,
    pub(crate) field_lines: std::collections::BTreeMap<usize, Vec<usize>>,
    /// UTF-8 offsets of font changes relative to each note's first visible run.
    pub(crate) note_fonts: std::collections::BTreeMap<usize, Vec<(u32, u16)>>,
    pub(crate) note_lines: std::collections::BTreeMap<usize, Vec<usize>>,
    /// Body text offset of each picture opened directly in the main story.
    pub(crate) pictures: Vec<InlinePicture>,
    /// Indexed like the raw pictures. Only paired renditions have a selection.
    pub(crate) picture_selection: Vec<Option<bool>>,
    pub(crate) unplaced_pictures: Vec<usize>,
    /// Main-story UTF-8 offsets of top-level tables, in table order.
    pub(crate) table_starts: Vec<TableSource>,
    /// Deleted paragraph marks beside grids take no visible space. Unlike
    /// hidden separators, they must survive a change to the adjacent table.
    pub(crate) deleted_table_marks: Vec<DeletedMark>,
    pub(crate) row_marks: Vec<RowMark>,
    pub(crate) cell_marks: bool,
    pub(crate) cell_annotations: Vec<usize>,
    pub(crate) table_order: std::collections::BTreeMap<usize, (usize, usize)>,
    pub(crate) picture_order: std::collections::BTreeMap<usize, (usize, usize)>,
    pub(crate) pending_deleted_mark: Option<(usize, Option<usize>)>,
    /// Revision indices of structural marks before tables, in document order.
    pub(crate) table_mark_revisions: Vec<usize>,
    /// UTF-8 offsets of the same marks, including those without a revision.
    pub(crate) deleted_mark_ends: Vec<usize>,
    /// Main-story event index, deletion index and UTF-8 offset inside the deletion.
    pub(crate) deleted_breaks: Vec<(usize, usize, usize)>,
    deleted_formats: Vec<(usize, usize, crate::Formatting)>,
    pub(crate) formatted_cell_text: bool,
    pub(crate) mixed_story_formatting: bool,
    pub(crate) unicode_fallback_control: bool,
    /// UTF-8 offsets alternating between entering and leaving an explicit
    /// reference to color slot zero. Usually empty.
    pub(crate) zero_color_transitions: Vec<usize>,
    pub(crate) flattened_story_paragraphs: bool,
    pub(crate) discarded_field_result_controls: bool,
    pub(crate) deleted_drawing_text: bool,
    pub(crate) removed_field: bool,
    /// Revisions apart from the paragraphs' own runs, in order: results of
    /// deleted fields, which lie inside the field's group, and deleted
    /// paragraph marks in cells.
    pub(crate) detached_revisions: Vec<usize>,
    /// Closing token of each field in the model, in parser completion order.
    pub(crate) field_ends: Vec<usize>,
    /// Complete standalone deleted fields in the body, as token ranges.
    pub(crate) deleted_body_fields: Vec<Range<usize>>,
    /// Deleted attachments inside fields, counted as unknown syntax.
    pub(crate) deleted_field_payloads: usize,
    pub(crate) removed_note: bool,
    pub(crate) removed_comment: bool,
    pub(crate) story_insertions: u32,
    pub(crate) deletions: crate::review::deletions::Stories,
    /// Field index and cell or row separators at byte offsets in its cache.
    pub(crate) field_tables: Vec<(usize, Vec<(usize, char)>)>,
}

/// A visibility run. Offsets are UTF-8 bytes in the current
/// field result. Unmarked, visible results require no additional storage.
#[derive(Debug, Clone)]
pub(crate) struct LinkRange {
    pub(crate) field: u16,
    pub(crate) bytes: Range<u32>,
    pub(crate) hidden: bool,
}

/// One contiguous piece of field text. Ranges refer to the parser transport.
#[derive(Debug, Clone)]
pub(crate) struct LinkSpan {
    // Both field count and decoded instruction bytes are bounded by 65,536.
    pub(crate) field: u16,
    pub(crate) bytes: Range<usize>,
    pub(crate) part: LinkPart,
}

#[derive(Debug, Clone)]
pub(crate) enum LinkPart {
    // The last byte of a maximum-length instruction still fits in u16.
    Instruction(std::ops::RangeInclusive<u16>),
    Text(LinkFormat),
    Destination,
    Cache { stale: bool },
}

#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub(crate) struct LinkFormat {
    pub(crate) font: Option<u16>,
    pub(crate) color: Option<u16>,
    pub(crate) size: Option<std::num::NonZeroU16>,
    pub(crate) bold: Option<bool>,
    pub(crate) italic: Option<bool>,
    pub(crate) underline: Option<crate::UnderlineStyle>,
}

impl LinkFormat {
    pub(crate) fn inherited(f: crate::Formatting) -> Self {
        let plain = crate::Formatting::default();
        Self {
            font: (f.font_ref != plain.font_ref).then_some(f.font_ref),
            color: (f.color_ref != plain.color_ref).then_some(f.color_ref),
            size: (f.font_size != plain.font_size).then_some(f.font_size),
            bold: f.bold.then_some(true),
            italic: f.italic.then_some(true),
            underline: (f.underline != plain.underline).then_some(f.underline),
        }
    }
}

impl TextProvenance {
    pub(crate) fn deletion_run(
        &mut self,
        index: usize,
        offset: usize,
        format: crate::Formatting,
    ) -> crate::Result<()> {
        let old = self
            .deleted_formats
            .last()
            .filter(|v| v.0 == index)
            .map_or_else(crate::Formatting::default, |v| v.2);
        if old != format {
            let limit = crate::annotation::MAX_REVISION_TEXT_TOTAL_BYTES;
            let bytes = self
                .deleted_formats
                .len()
                .saturating_add(1)
                .saturating_mul(size_of::<(usize, usize, crate::Formatting)>());
            if bytes > limit {
                return Err(crate::Error::LimitExceeded {
                    resource: "deleted revision formatting bytes",
                    observed: bytes,
                    limit,
                });
            }
            crate::error::try_reserve_one(&mut self.deleted_formats, "deleted revision formats")?;
            self.deleted_formats.push((index, offset, format));
        }
        Ok(())
    }

    pub(crate) fn deletion_formats(
        &self,
        index: usize,
    ) -> impl Iterator<Item = (usize, &crate::Formatting)> {
        let start = self.deleted_formats.partition_point(|v| v.0 < index);
        self.deleted_formats
            .iter()
            .skip(start)
            .take_while(move |v| v.0 == index)
            .map(|v| (v.1, &v.2))
    }

    pub(crate) fn set_table_start(&mut self, index: usize, body: Option<usize>) {
        let table = TableSource {
            offset: None,
            body,
            separator: None,
            leading_text: None,
            leading_field: None,
        };
        // An empty provisional table has no semantic table record. Reuse
        // its slot when the next table begins at the same index.
        if let Some(start) = self.table_starts.get_mut(index) {
            *start = table;
        } else if index == self.table_starts.len() {
            self.table_starts.push(table);
        }
    }

    pub(crate) fn table_start(&self, index: usize) -> Option<usize> {
        self.table_starts.get(index)?.offset
    }

    pub(crate) fn push_cell(&mut self, key: CellKey, source: StorySource) {
        if self.cells.last().is_none_or(|(last, _)| *last < key) {
            self.cells.push((key, source));
        }
    }

    pub(crate) fn push_header_footer_paragraph(
        &mut self,
        key: StoryParagraphKey,
        source: StorySource,
    ) {
        if self
            .header_footer_paragraphs
            .last()
            .is_none_or(|(last, _)| *last < key)
        {
            self.header_footer_paragraphs.push((key, source));
        }
    }

    pub(crate) fn push_note(&mut self, index: usize, source: StorySource) {
        if self.notes.last().is_none_or(|(last, _)| *last < index) {
            self.notes.push((index, source));
        }
    }

    pub(crate) fn push_annotation(&mut self, index: usize, source: StorySource) {
        if self
            .annotations
            .last()
            .is_none_or(|(last, _)| *last < index)
        {
            self.annotations.push((index, source));
        }
    }

    pub(crate) fn push_picture(
        &mut self,
        index: usize,
        offset: usize,
        token: usize,
        wrapper: Option<crate::PictureCompatibilityKind>,
    ) {
        if self.pictures.last().is_none_or(|last| last.index < index) {
            self.pictures.push(InlinePicture {
                index,
                offset,
                token,
                wrapper,
            });
        }
    }

    pub(crate) fn picture(&self, index: usize) -> Option<usize> {
        self.pictures
            .binary_search_by_key(&index, |p| p.index)
            .ok()
            .and_then(|position| self.pictures.get(position))
            .filter(|p| p.wrapper.is_none())
            .map(|p| p.offset)
    }

    pub(crate) fn cell_end(&self, ordinal: usize) -> Option<(CellKey, Option<usize>)> {
        self.cells
            .get(ordinal)
            .map(|(key, source)| (*key, source.terminator))
    }

    pub(crate) fn cell(&self, key: CellKey) -> Option<&StorySource> {
        lookup(&self.cells, &key)
    }

    pub(crate) fn header_footer_paragraph(&self, key: StoryParagraphKey) -> Option<&StorySource> {
        lookup(&self.header_footer_paragraphs, &key)
    }

    pub(crate) fn note(&self, index: usize) -> Option<&StorySource> {
        lookup(&self.notes, &index)
    }

    pub(crate) fn annotation(&self, index: usize) -> Option<&StorySource> {
        lookup(&self.annotations, &index)
    }
}

fn lookup<'a, K: Ord>(entries: &'a [(K, StorySource)], key: &K) -> Option<&'a StorySource> {
    entries
        .binary_search_by(|(candidate, _)| candidate.cmp(key))
        .ok()
        .and_then(|index| entries.get(index))
        .map(|(_, source)| source)
}

impl crate::Package {
    /// Loss of deleted fields, notes or comments during conversion.
    #[must_use]
    pub fn deletion_warning(&self) -> Option<&'static str> {
        let p = self.model().text_provenance();
        if p.removed_comment {
            return Some(match (p.removed_field, p.removed_note) {
                (true, true) => {
                    "RTF deleted fields, notes and comments were omitted. Keep the original to restore them."
                },
                (true, false) => {
                    "RTF deleted fields and comments were omitted. Keep the original to restore them."
                },
                (false, true) => {
                    "RTF deleted notes and comments were omitted. Keep the original to restore them."
                },
                _ => "RTF deleted comments were omitted. Keep the original to restore them.",
            });
        }
        match (p.removed_field, p.removed_note) {
            (true, true) => Some(
                "RTF deleted field content and deleted note references were omitted. Use the original to restore them.",
            ),
            (true, false) => Some(
                "RTF deleted field content was omitted. Use the original to restore instructions and objects.",
            ),
            (false, true) => Some(
                "RTF deleted note references and their notes were omitted. Use the original to restore them.",
            ),
            _ => None,
        }
    }

    /// Whether the deletion ends at the paragraph boundary before a body table.
    #[must_use]
    pub fn deleted_table_mark(&self, revision: usize) -> bool {
        self.model()
            .text_provenance()
            .table_mark_revisions
            .binary_search(&revision)
            .is_ok()
    }

    /// Names of unsupported character controls and destinations in body link labels.
    pub fn hyperlink_omissions(&self) -> impl Iterator<Item = &str> {
        self.model()
            .text_provenance()
            .link_omissions
            .iter()
            .map(AsRef::as_ref)
    }

    /// Whether the comment at this index is anchored in a table cell.
    #[must_use]
    pub fn annotation_in_cell(&self, index: usize) -> bool {
        self.model()
            .text_provenance()
            .cell_annotations
            .binary_search(&index)
            .is_ok()
    }

    /// Whether a table cell holds a bookmark or a note. Such a bookmark has
    /// the text position of the body text that follows its table.
    #[must_use]
    pub fn has_cell_marks(&self) -> bool {
        self.model().text_provenance().cell_marks
    }

    /// Number of preceding paragraphs and possible loss of character formatting, notes or
    /// bookmarks when projecting tables as plain text cells. A table from a
    /// different story or with no source anchor has no replay position.
    #[must_use]
    pub fn table_replay_position(&self, index: usize) -> Option<(usize, bool)> {
        let provenance = self.model().text_provenance();
        let table = provenance.table_starts.get(index)?;
        Some((
            table.body?,
            provenance.formatted_cell_text || provenance.cell_marks,
        ))
    }
}

/// The owning field, its form destination and the tokens contributing to
/// the displayed result. Formatting groups between text spans stay put.
#[derive(Debug, Clone, Default)]
pub(crate) struct FormSource {
    pub(crate) field: Option<usize>,
    pub(crate) destination: usize,
    pub(crate) text: Vec<Range<usize>>,
}
