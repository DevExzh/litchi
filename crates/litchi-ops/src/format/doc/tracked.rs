//! Visible DOC text and its coordinates in the stored story.
use std::borrow::Cow;

use litchi_core::Position;
use litchi_doc::{Cell, CpRange, Paragraph, StoryBlockKind, parts::text::display_text_breaks};

use super::{Doc, marks::visible};
use crate::Result;

impl Doc {
    pub(super) fn reference_deleted(&self, at: u32) -> bool {
        CpRange::new(at, at.saturating_add(1)).is_some_and(|r| self.has_deletion(r))
    }

    pub(super) fn has_deletion(&self, range: CpRange) -> bool {
        let ranges = self.parsed().deleted_ranges();
        let first = ranges.partition_point(|r| r.end() <= range.start());
        ranges.get(first).is_some_and(|r| r.start() < range.end())
    }

    /// Split a visible interval around deleted runs. The returned positions
    /// are relative to the stored paragraph. An insertion beside a deletion
    /// goes after it.
    pub(super) fn stored_spans(
        &self,
        range: CpRange,
        mut start: u32,
        mut end: u32,
    ) -> Vec<(u32, u32)> {
        let hidden = self.parsed().deleted_ranges();
        let first = hidden.partition_point(|r| r.end() <= range.start());
        let mut spans = Vec::new();
        for deletion in &hidden[first..] {
            let left = deletion.start().saturating_sub(range.start());
            if left >= range.len() || (left >= end && left > start) {
                break;
            }
            if left > start {
                spans.push((start, left));
                start = left;
            }
            let width = (deletion.end().min(range.end()) - range.start()) - left;
            start += width;
            end += width;
        }
        spans.push((start, end));
        spans
    }

    /// Only the paragraphs that actually intersect a deletion need a new string.
    pub(super) fn tracked_content(&self, position: Position) -> Result<Option<CpRange>> {
        let reader = self.parsed();
        let ranges = reader.deleted_ranges();
        if ranges.is_empty() {
            return Ok(None);
        }
        let Some(block) = reader
            .body_blocks()?
            .get_kind(StoryBlockKind::Paragraph, position)
        else {
            return Ok(None);
        };
        let range = block.cp_range();
        if !self.has_deletion(range) {
            return Ok(None);
        }
        let raw = reader.text_in_range(range);
        // The trailing paragraph and section marks are one UTF-16 unit each.
        let marks = raw.strip_suffix('\r').map_or_else(
            || raw.len() - raw.trim_end_matches(['\x0c', '\x07']).len(),
            |_| 1,
        );
        Ok(CpRange::new(
            range.start(),
            range
                .end()
                .saturating_sub(u32::try_from(marks).unwrap_or(0)),
        ))
    }

    pub(super) fn current_paragraph<'a>(
        &'a self,
        position: Position,
        stored: Option<&'a str>,
    ) -> Result<Cow<'a, str>> {
        let stored = match stored {
            Some(text) => text,
            None => self.body_paragraph_at(position)?.ok_or_else(|| {
                crate::Error::new(
                    crate::Code::PathNotFound,
                    "the DOC paragraph is outside the main story",
                )
                .with_format(litchi_core::FileFormat::Doc)
            })?,
        };
        if let Some(range) = self.tracked_content(position)? {
            let mut text = self.parsed().current_text_in_range(range).into_owned();
            if let Cow::Owned(converted) = display_text_breaks(&text) {
                text = converted;
            }
            return Ok(Cow::Owned(text));
        }
        Ok(display_text_breaks(stored))
    }
}

pub(super) fn run_count(doc: &Doc, p: &Paragraph) -> usize {
    if doc.parsed().deleted_ranges().is_empty() {
        return p.iter_runs().len();
    }
    runs(p).count()
}

pub(super) fn runs(p: &Paragraph) -> impl Iterator<Item = &litchi_doc::Run> {
    p.iter_runs()
        .filter(|r| r.properties().is_revision_deleted != Some(true))
}

pub(super) fn paragraph_text(p: &Paragraph) -> Result<Cow<'_, str>> {
    if p.iter_runs()
        .all(|r| r.properties().is_revision_deleted != Some(true))
    {
        return Ok(visible(p.text()?));
    }
    let mut out = String::new();
    for run in runs(p) {
        out.push_str(&visible(&run.displayed_text()));
    }
    Ok(Cow::Owned(out))
}

pub(crate) fn cell_text<'a>(doc: &Doc, cell: &'a Cell) -> Result<Cow<'a, str>> {
    let ranges = doc.parsed().deleted_ranges();
    if ranges.is_empty()
        || cell
            .cp_range()
            .is_some_and(|range| !doc.has_deletion(range))
    {
        return Ok(Cow::Borrowed(cell.text()?));
    }
    let mut text = String::new();
    for (i, index) in cell.direct_paragraph_indices().enumerate() {
        if i != 0 {
            text.push('\n');
        }
        text.push_str(&paragraph_text(&cell.paragraphs_including_nested()[index])?);
    }
    Ok(Cow::Owned(text))
}

/// Field positions have already been made absolute by the caller.
pub(super) fn project_result(doc: &Doc, field: &mut litchi_doc::FieldText) {
    let reader = doc.parsed();
    if !reader.deleted_ranges().is_empty()
        && let Some((start, end)) = field.field.result_range()
        && let Some(range) = CpRange::new(start, end)
        && let Cow::Owned(text) = reader.current_text_in_range(range)
    {
        field.result = Some(text);
    }
}
