//! Fields in every story of a DOC file.

use super::super::Doc;
use crate::error::Result;
use crate::refresh::{Instruction, word_field};
use std::collections::HashMap;

/// The result of a new field, when litchi knows it without a page layout,
/// a clock or other fields.
pub(in crate::format::doc) fn result(doc: &Doc, instruction: &str) -> Result<Option<String>> {
    let parsed = Instruction::parse(instruction);
    let Some(kind) = super::super::marks::keyword(instruction) else {
        return Ok(None);
    };
    if kind == "SEQ" {
        return Ok(None);
    }
    let metadata = doc.metadata()?.unwrap_or_default();
    let reader = doc.reader()?;
    let bookmark = |name: &str| {
        let bookmark = reader
            .bookmarks()
            .ok()?
            .into_iter()
            .find(|b| b.name.eq_ignore_ascii_case(name))?;
        let range = litchi_doc::CpRange::new(bookmark.start, bookmark.end)?;
        Some(super::super::marks::result_text(&reader.text_in_range(range)).into_owned())
    };
    let counts = || super::super::refresh::story_counts(doc);
    Ok(word_field(
        &kind,
        &parsed,
        &metadata,
        None,
        &mut HashMap::new(),
        bookmark,
        counts,
    )
    .ok())
}
