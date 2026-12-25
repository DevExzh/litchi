//! The entries of a table of contents.

use super::stories::{plain, stored};
use super::{Edit, Error, ParagraphValue, Refusal, Result};
use crate::parts::fields::FieldType;
use crate::sprm_operations::SPRM_P_CHG_TABS_PAPX;
use crate::tracked_revision::{BookmarkRange, Splices, StorySlot, StoryText};
use litchi_core::Position;

/// `fHasSep` and `fNested` of the `grffldEnd` of a field in another.
const NESTED: u8 = 0xc0;
/// `fResultDirty`: a word processor computes the result when it opens the
/// file.
const DIRTY: u8 = 0x04;
const LOCKED: u8 = 0x10;

/// One entry of a table of contents.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
#[non_exhaustive]
pub struct ContentsEntry {
    /// The outline level, from 1 to 9.
    pub level: u8,
    /// The paragraph style, or `None` for an indent by the level.
    pub style: Option<u16>,
    /// The text of the heading.
    pub text: String,
    /// The bookmark of the heading.
    pub anchor: Option<String>,
    /// The page number, empty while it is not known, or `None` to show none.
    pub page: Option<String>,
}

impl ContentsEntry {
    /// An entry without a page number.
    #[must_use]
    pub fn new(level: u8, text: impl Into<String>) -> Self {
        Self {
            level,
            text: text.into(),
            ..Self::default()
        }
    }
}

/// The new content of a table of contents.
#[derive(Clone, Copy, Debug, Default)]
#[non_exhaustive]
pub struct Contents<'a> {
    /// The entries in order.
    pub entries: &'a [ContentsEntry],
    /// Make each entry a link to its heading.
    pub hyperlinks: bool,
    /// The text before a page number. `None` is a tab.
    pub separator: Option<&'a str>,
    /// The place of the right tab stop of the page numbers, in twips.
    pub tab: i16,
    /// Ask a word processor to update the table when it opens the file.
    pub dirty: bool,
    /// Bookmarks to add around ordinary body paragraphs first.
    pub bookmarks: &'a [(Position, String)],
}

impl Edit {
    /// Replace the result of the main-story `TOC` field that begins at
    /// `start`: one paragraph for each entry, then the paragraph where the
    /// field ends.
    pub(crate) fn set_contents(&mut self, start: u32, contents: &Contents<'_>) -> Result<()> {
        let (_, separator, end) = self
            .main_fields()?
            .into_iter()
            .find(|&(begin, ..)| begin == start)
            .ok_or(Error::Refused(Refusal::FieldNotFound))?;
        let paragraphs = super::source_paragraphs(&self.editor)?;
        self.contents_are_plain(start, end)?;
        let invalid = Error::Invalid;
        let instruction = self
            .editor
            .decode_text_range(start + 1, separator.unwrap_or(end))
            .map_err(invalid)?;
        let chpx = plain(
            &self
                .editor
                .character_grpprl_at(start + 1)
                .map_err(invalid)?,
        )?;
        let flags = self
            .editor
            .main_field_markers()
            .into_iter()
            .find(|&(cp, _)| cp == end)
            .map_or(0, |(_, record)| record[1] & LOCKED);

        let mut text = StoryText::default();
        let mark = |text: &mut StoryText, mark, flags| {
            text.field_mark(mark, flags, &chpx).map_err(Error::Invalid)
        };
        mark(&mut text, '\u{13}', FieldType::TableOfContents.as_u8())?;
        text.text(&stored(&instruction)?, &chpx);
        mark(&mut text, '\u{14}', 0xff)?;
        let mut names = self.editor.bookmark_ranges().map_err(invalid)?;
        for entry in contents.entries {
            let link = entry.anchor.as_deref().filter(|_| contents.hyperlinks);
            if let Some(anchor) = link {
                mark(&mut text, '\u{13}', FieldType::Hyperlink.as_u8())?;
                text.text(&stored(&format!(" HYPERLINK \\l \"{anchor}\" "))?, &chpx);
                mark(&mut text, '\u{14}', 0xff)?;
            }
            text.text(&stored(&entry.text)?, &chpx);
            if let Some(page) = &entry.page {
                text.text(&stored(contents.separator.unwrap_or("\t"))?, &chpx);
                if let Some(anchor) = &entry.anchor {
                    mark(&mut text, '\u{13}', FieldType::PageRef.as_u8())?;
                    text.text(&stored(&format!(" PAGEREF {anchor} \\h "))?, &chpx);
                    mark(&mut text, '\u{14}', 0xff)?;
                    text.text(&stored(page)?, &chpx);
                    mark(&mut text, '\u{15}', NESTED)?;
                } else {
                    text.text(&stored(page)?, &chpx);
                }
            }
            if link.is_some() {
                mark(&mut text, '\u{15}', NESTED)?;
            }
            let papx = self.entry_layout(entry, contents)?;
            text.paragraph(&chpx, &papx).map_err(invalid)?;
        }
        let dirty = if contents.dirty { DIRTY } else { 0 };
        mark(&mut text, '\u{15}', 0x80 | flags | dirty)?;

        let added = text.len().map_err(invalid)? as usize;
        self.ensure_replacement_capacity(added)?;
        self.ensure_operation_capacity()?;
        self.refuse_tracked(start, end + 1)?;
        let mut candidate = self.editor.clone();
        if !contents.bookmarks.is_empty() {
            for (position, name) in contents.bookmarks {
                let paragraph = paragraphs
                    .get(position.get())
                    .ok_or(Error::Refused(Refusal::ParagraphNotFound))?;
                names.push(BookmarkRange {
                    name: name.clone(),
                    start: paragraph.start_cp,
                    end: paragraph.end_cp,
                });
            }
            candidate.set_bookmarks(&names).map_err(invalid)?;
        }
        let mut work = Splices::default();
        candidate
            .splice_story(&mut work, StorySlot::Main, 0, (start, end + 1), &text)
            .map_err(super::stories::anchored)?;
        self.adopt_stories(candidate, work, added)
    }

    /// Remove the paragraphs of the main-story `TOC` field that begins at
    /// `start`, and the title above them.
    pub(crate) fn remove_contents(&mut self, start: u32) -> Result<()> {
        let (.., end) = self
            .main_fields()?
            .into_iter()
            .find(|&(begin, ..)| begin == start)
            .ok_or(Error::Refused(Refusal::FieldNotFound))?;
        self.contents_are_plain(start, end)?;
        let paragraphs = super::source_paragraphs(&self.editor)?;
        let first = paragraphs
            .iter()
            .position(|paragraph| paragraph.start_cp <= start && start <= paragraph.end_cp)
            .ok_or(Error::Refused(Refusal::ParagraphNotFound))?;
        let mut from = paragraphs[first].start_cp;
        let mark = self
            .editor
            .story_mark_after(end)
            .map_err(Error::Invalid)?
            .ok_or(Error::Refused(Refusal::ParagraphNotFound))?;
        let sheet = self.editor.stylesheet().map_err(Error::Invalid)?;
        if let Some(title) = first.checked_sub(1).map(|title| &paragraphs[title])
            && title.end_cp + 1 == from
        {
            let papx = self
                .editor
                .paragraph_grpprl(title.end_cp)
                .map_err(Error::Invalid)?;
            if sheet
                .get(u16::from_le_bytes([papx[0], papx[1]]))
                .is_some_and(|style| style.name.eq_ignore_ascii_case(CONTENTS_TITLE))
            {
                from = title.start_cp;
            }
        }
        // The last paragraph mark of the body stays.
        let (_, limit) = self
            .editor
            .story_range(StorySlot::Main as usize)
            .map_err(Error::Invalid)?;
        let to = if mark + 1 == limit { mark } else { mark + 1 };
        self.ensure_operation_capacity()?;
        self.refuse_tracked(from, to)?;
        let mut candidate = self.editor.clone();
        let mut work = Splices::default();
        candidate
            .splice_story(
                &mut work,
                StorySlot::Main,
                0,
                (from, to),
                &StoryText::default(),
            )
            .map_err(super::stories::anchored)?;
        self.adopt_stories(candidate, work, 0)
    }

    /// Refuse a table of contents in a table cell or across a section.
    fn contents_are_plain(&self, start: u32, end: u32) -> Result<()> {
        let refusal = Error::Refused(Refusal::StructuralContent);
        let text = self
            .editor
            .decode_text_range(start, end)
            .map_err(Error::Invalid)?;
        let mark = self
            .editor
            .story_mark_after(end)
            .map_err(Error::Invalid)?
            .ok_or(Error::Refused(Refusal::ParagraphNotFound))?;
        let papx = self.editor.paragraph_grpprl(mark).map_err(Error::Invalid)?;
        let in_table = crate::parts::pap::ParagraphProperties::from_sprm(&papx[2..])
            .map_err(Error::Invalid)?
            .in_table;
        if in_table || text.contains(['\u{7}', '\u{c}']) {
            return Err(refusal);
        }
        Ok(())
    }

    fn entry_layout(&self, entry: &ContentsEntry, contents: &Contents<'_>) -> Result<Vec<u8>> {
        let mut papx = match entry.style {
            Some(style) => style.to_le_bytes().to_vec(),
            None => {
                let sheet = self.editor.stylesheet().map_err(Error::Invalid)?;
                let indent = i16::from(entry.level.clamp(1, 9) - 1) * CONTENTS_INDENT;
                Self::updated_layout(&[0, 0], None, &[ParagraphValue::LeftIndent(indent)], &sheet)?
            },
        };
        if entry.page.is_some() && contents.separator.is_none() {
            // No stop removed, one added: right-aligned with dots.
            papx.extend_from_slice(&SPRM_P_CHG_TABS_PAPX.to_le_bytes());
            papx.extend_from_slice(&[5, 0, 1]);
            papx.extend_from_slice(&contents.tab.to_le_bytes());
            papx.push(2 | 1 << 3);
        }
        Ok(papx)
    }
}

/// The indent of each level of an entry without a style, in twips, as in
/// the `toc` styles of Word.
pub const CONTENTS_INDENT: i16 = 220;

/// The name of the paragraph style of the title of a table of contents.
pub const CONTENTS_TITLE: &str = "TOC Heading";
