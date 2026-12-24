//! Changes to the DOC stylesheet.
use super::{Edit, Result, body_text::StyleUpdate};

impl Edit<'_> {
    /// Update one paragraph or character style, or append at the current
    /// style count when the update supplies a kind and name.
    ///
    /// # Errors
    ///
    /// Refuses incompatible references, cycles, invalid formatting or an
    /// edit that would exceed a stylesheet or transaction limit.
    pub fn write_style(&mut self, index: u16, update: &StyleUpdate<'_>) -> Result<()> {
        self.inner_mut()?
            .write_style(index, update)
            .map_err(Into::into)
    }
}

impl Edit<'_> {
    /// Clear an unused custom paragraph or character style without
    /// renumbering other styles.
    ///
    /// # Errors
    ///
    /// Refuses fixed, referenced or unavailable styles and documents
    /// whose style references cannot be checked.
    pub fn remove_style(&mut self, index: u16) -> Result<()> {
        self.inner_mut()?.remove_style(index).map_err(Into::into)
    }
}
