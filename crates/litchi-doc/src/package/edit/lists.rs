//! Changes to the list tables of a DOC document.
use super::{Edit, Result};

impl Edit<'_> {
    /// Stage consecutive changes to list definitions and instances.
    ///
    /// # Errors
    /// Returns an error if the document cannot be edited or its list tables
    /// are malformed.
    pub fn lists(&mut self) -> Result<crate::body_text::ListEdits<'_>> {
        self.inner_mut()?.lists().map_err(Into::into)
    }
}
