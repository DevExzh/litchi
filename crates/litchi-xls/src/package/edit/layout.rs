//! Row and column layout in a package edit.

use super::{Edit, Error, Result};
use crate::cell_values;

impl Edit {
    /// Store a column layout record if absent, keeping the worksheet defaults.
    ///
    /// # Errors
    ///
    /// Returns a selector, layout, axis-overlap or bound error.
    pub fn ensure_column<'a>(
        &mut self,
        selector: impl Into<cell_values::Selector<'a>>,
        column: u8,
    ) -> Result<()> {
        self.inner_mut()?
            .ensure_column(selector.into(), column)
            .map_err(Error::from)
    }

    /// Store a row layout record if absent, keeping the worksheet defaults.
    ///
    /// # Errors
    ///
    /// Returns a selector, layout, axis-overlap or bound error.
    pub fn ensure_row<'a>(
        &mut self,
        selector: impl Into<cell_values::Selector<'a>>,
        row: u16,
    ) -> Result<()> {
        self.inner_mut()?
            .ensure_row(selector.into(), row)
            .map_err(Error::from)
    }

    /// Apply a row's layout fields together and report whether this call changed the row.
    ///
    /// Height is in twips. An omitted field keeps its current value.
    ///
    /// # Errors
    ///
    /// Returns a typed range, protection, selector, axis-overlap or bound refusal.
    pub fn set_row_layout<'a>(
        &mut self,
        selector: impl Into<cell_values::Selector<'a>>,
        row: u16,
        height: Option<u16>,
        hidden: Option<bool>,
        level: Option<u8>,
        collapsed: Option<bool>,
    ) -> Result<bool> {
        self.inner_mut()?
            .set_row_layout(selector.into(), row, height, hidden, level, collapsed)
            .map_err(Error::from)
    }

    /// Set one row's height in twips and mark it custom.
    ///
    /// # Errors
    ///
    /// Returns a typed range, selector, axis-overlap or bound refusal.
    pub fn set_row_height<'a>(
        &mut self,
        selector: impl Into<cell_values::Selector<'a>>,
        row: u16,
        twips: u16,
    ) -> Result<()> {
        self.inner_mut()?
            .set_row_height(selector.into(), row, twips)
            .map_err(Error::from)
    }

    /// Restore the sheet height and clear a stored row's custom height flag.
    ///
    /// # Errors
    /// Returns a selector, layout, axis-overlap or bound error.
    pub fn reset_row_height<'a>(
        &mut self,
        selector: impl Into<cell_values::Selector<'a>>,
        row: u16,
    ) -> Result<bool> {
        self.inner_mut()?
            .reset_row_height(selector.into(), row)
            .map_err(Error::from)
    }

    /// Hide or show one row.
    ///
    /// # Errors
    ///
    /// Returns a typed selector, axis-overlap or bound refusal.
    pub fn set_row_hidden<'a>(
        &mut self,
        selector: impl Into<cell_values::Selector<'a>>,
        row: u16,
        hidden: bool,
    ) -> Result<()> {
        self.inner_mut()?
            .set_row_hidden(selector.into(), row, hidden)
            .map_err(Error::from)
    }

    /// Set one column's width in 1/256 character.
    ///
    /// # Errors
    ///
    /// Returns a typed range, selector, record-layout, axis-overlap or bound
    /// refusal.
    pub fn set_column_width<'a>(
        &mut self,
        selector: impl Into<cell_values::Selector<'a>>,
        column: u8,
        width: u16,
    ) -> Result<()> {
        self.inner_mut()?
            .set_column_width(selector.into(), column, width)
            .map_err(Error::from)
    }

    /// Set the BIFF8 best-fit marker without changing the stored column width.
    ///
    /// # Errors
    ///
    /// Returns a typed selector, record-layout, axis-overlap or bound refusal.
    pub fn set_column_best_fit<'a>(
        &mut self,
        selector: impl Into<cell_values::Selector<'a>>,
        column: u8,
        best_fit: bool,
    ) -> Result<()> {
        self.inner_mut()?
            .set_column_best_fit(selector.into(), column, best_fit)
            .map_err(Error::from)
    }

    /// Hide or show one column.
    ///
    /// # Errors
    ///
    /// Returns a typed selector, record-layout, axis-overlap or bound
    /// refusal.
    pub fn set_column_hidden<'a>(
        &mut self,
        selector: impl Into<cell_values::Selector<'a>>,
        column: u8,
        hidden: bool,
    ) -> Result<()> {
        self.inner_mut()?
            .set_column_hidden(selector.into(), column, hidden)
            .map_err(Error::from)
    }

    /// Set a row's outline level (0 through 7) or collapsed marker.
    /// An omitted field keeps its value. Visibility is independent.
    ///
    /// # Errors
    ///
    /// Returns a typed range, selector, axis-overlap or bound refusal.
    pub fn set_row_outline<'a>(
        &mut self,
        selector: impl Into<cell_values::Selector<'a>>,
        row: u16,
        level: Option<u8>,
        collapsed: Option<bool>,
    ) -> Result<()> {
        self.inner_mut()?
            .set_row_outline(selector.into(), row, level, collapsed)
            .map_err(Error::from)
    }

    /// Set a column's outline level (0 through 7) or collapsed marker.
    /// An omitted field keeps its value. Visibility is independent.
    ///
    /// # Errors
    ///
    /// Returns a typed range, selector, axis-overlap or bound refusal.
    pub fn set_column_outline<'a>(
        &mut self,
        selector: impl Into<cell_values::Selector<'a>>,
        column: u8,
        level: Option<u8>,
        collapsed: Option<bool>,
    ) -> Result<()> {
        self.inner_mut()?
            .set_column_outline(selector.into(), column, level, collapsed)
            .map_err(Error::from)
    }
}
