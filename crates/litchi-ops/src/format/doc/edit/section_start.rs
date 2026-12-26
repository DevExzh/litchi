//! The paragraph that a section break leaves behind it.

use super::super::Doc;
use super::Node;
use crate::error::Result;
use litchi_core::Position;

/// The section breaks that open the stored or shown text at `range`. They
/// belong to the section before it and keep their own formatting.
pub(super) fn section_breaks(doc: &Doc, range: litchi_doc::CpRange, text: &str) -> Result<u32> {
    let is_break = |b: &u8| matches!(b, b'\n' | b'\x0c');
    if !text.as_bytes().first().is_some_and(is_break) {
        return Ok(0);
    }
    let sections = doc.reader()?.sections();
    let shown = text.as_bytes().iter().take_while(|b| is_break(b)).count();
    let limit = u32::try_from(shown).map_or(range.end(), |n| range.start().saturating_add(n));
    let index = sections.partition_point(|section| section.start_cp <= limit);
    Ok(index
        .checked_sub(1)
        .map_or(0, |i| sections[i].start_cp.saturating_sub(range.start())))
}

pub(super) fn run_of_breaks(doc: &Doc, run: &litchi_doc::Run) -> Result<bool> {
    match run.cp_range() {
        Some(range) if !range.is_empty() => {
            Ok(section_breaks(doc, range, run.text()?)? == range.len())
        },
        _ => Ok(false),
    }
}

impl Doc {
    /// Whether appended `text` belongs in the empty paragraph that a section
    /// break leaves at the end of the document, which would show as a blank
    /// line. The caller inserts the text and removes that paragraph. An empty
    /// addition stays a paragraph of its own.
    pub(in crate::format::doc) fn fills_section(&self, text: &str) -> Result<bool> {
        let Some(last) = self.body_paragraph_count()?.checked_sub(1) else {
            return Ok(false);
        };
        if text.is_empty() || self.reader()?.sections().len() < 2 {
            return Ok(false);
        }
        let node = Node::paragraph(self, Position::new(last));
        let (Some(paragraph), Some(shown)) = (node.native_paragraph()?, node.paragraph_text()?)
        else {
            return Ok(false);
        };
        let Some(range) = paragraph.content_cp_range() else {
            return Ok(false);
        };
        Ok(!range.is_empty() && section_breaks(self, range, &shown)? == range.len())
    }
}
