//! The breaks in the runs of a paragraph.
use super::super::node::{Node, Value};
use super::break_token;
use crate::error::Result;
use litchi_docx::{RunBreakType, RunContent};

/// The breaks of a paragraph value's addressable runs, in order: each
/// break's type and its run's index.
pub(super) fn breaks(paragraph: &Value) -> Result<Vec<(RunBreakType, usize)>> {
    let Value::Paragraph { paragraph, .. } = paragraph else {
        return Ok(Vec::new());
    };
    let mut found = Vec::new();
    for (index, run) in paragraph.addressable_runs()?.iter().enumerate() {
        for content in run.contents()? {
            if let RunContent::Break(run_break) = content {
                found.push((run_break.break_type, index));
            }
        }
    }
    Ok(found)
}

impl Node<'_> {
    /// The type of each break of a paragraph, `None` for a line break.
    /// Empty when no break states a type.
    pub(crate) fn break_types(&self) -> Result<Vec<Option<&'static str>>> {
        if let Value::Paragraph { paragraph, .. } = &self.value
            && !litchi_docx::document::raw::may_state_break_types(paragraph)
        {
            return Ok(Vec::new());
        }
        let types = breaks(&self.value)?.into_iter();
        Ok(types
            .map(|(kind, _)| match kind {
                RunBreakType::TextWrapping => None,
                kind => Some(break_token(kind)),
            })
            .collect())
    }
}
