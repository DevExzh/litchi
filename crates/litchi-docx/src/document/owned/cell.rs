//! Direct cell formatting in the main document.

use super::Edit;
use crate::document::{ElementPath, Result};

impl<P: Clone> Edit<P> {
    /// Edit the direct shading, borders, wrapping, fitting, end mark or grid
    /// span of a main-body table cell. A span may use free trailing columns.
    ///
    /// # Errors
    /// Refuses ambiguous positions, unsafe spans and unsupported properties.
    pub fn format_cell_at(
        &mut self,
        path: &ElementPath,
        change: &mut dyn FnMut(&mut crate::properties::Cell),
    ) -> Result<&mut Self> {
        self.inner_mut()?.format_cell_at(path, change)?;
        Ok(self)
    }

    /// Format the cell's own paragraphs and runs. In a cell without runs the
    /// first paragraph mark supplies formatting for future text. Set `fit` to squeeze each run to the preferred width, clear it
    /// with `Some(false)`, or keep run fitting unchanged with `None`.
    ///
    /// # Errors
    /// Refuses ambiguous cells or unsupported formatting. Enabling run fitting
    /// requires a positive preferred width in twips.
    pub fn format_cell_text_at(
        &mut self,
        path: &ElementPath,
        paragraph: &mut dyn FnMut(&mut crate::properties::Paragraph),
        run: &mut dyn FnMut(&mut crate::properties::Run),
        fit: Option<bool>,
    ) -> Result<&mut Self> {
        self.inner_mut()?
            .format_cell_text_at(path, paragraph, run, fit, false)?;
        Ok(self)
    }

    /// Format the cell's paragraphs and Word runs without touching equations.
    /// Use this for paragraph properties such as alignment and direction.
    /// For changes requiring uniform run coverage use [`Self::format_cell_text_at`].
    ///
    /// # Errors
    /// Refuses ambiguous cells, unsupported wrappers or unsafe property changes.
    pub fn format_cell_prose_at(
        &mut self,
        path: &ElementPath,
        paragraph: &mut dyn FnMut(&mut crate::properties::Paragraph),
        run: &mut dyn FnMut(&mut crate::properties::Run),
    ) -> Result<&mut Self> {
        self.inner_mut()?
            .format_cell_text_at(path, paragraph, run, None, true)?;
        Ok(self)
    }
}
