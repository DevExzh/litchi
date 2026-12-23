//! Bulk formatting of the runs of one paragraph.

use std::sync::Arc;

use super::{Conformance, Edit, ElementPath, Result, properties, spliced};
use litchi_core::Position;

impl Edit {
    /// Format every run in a paragraph, including runs inside hyperlinks.
    /// A paragraph without runs uses its paragraph mark for future text.
    ///
    /// # Errors
    /// Refuses unsupported wrappers, equations and unrepresentable changes.
    pub fn format_paragraph_runs_at(
        &mut self,
        path: &ElementPath,
        run: &mut dyn FnMut(&mut properties::Run),
    ) -> Result<&mut Self> {
        self.ensure_unmanaged("format_paragraph_runs")?;
        let (located, inherited) = self.element_with_scope(path, b"p")?;
        let before = self.element_bytes(located)?;
        let mode = properties::CellText::Write {
            paragraph: &mut |_| {},
            run,
            strict: matches!(self.projected.conformance, Conformance::Strict),
            allow_equations: false,
        };
        if let Some(after) = properties::paragraph_runs(&before, &inherited, mode)
            .map_err(spliced(Position::new(0)))?
        {
            self.replace_element(path, &before, &Arc::new(after))?;
        }
        Ok(self)
    }
}

impl<P: Clone> crate::document::Edit<P> {
    /// Format the runs of a paragraph or the mark of an empty paragraph.
    ///
    /// # Errors
    /// Refuses unsupported wrappers, equations and unrepresentable changes.
    pub fn format_paragraph_runs_at(
        &mut self,
        path: &ElementPath,
        run: &mut dyn FnMut(&mut properties::Run),
    ) -> Result<&mut Self> {
        self.inner_mut()?.format_paragraph_runs_at(path, run)?;
        Ok(self)
    }
}
