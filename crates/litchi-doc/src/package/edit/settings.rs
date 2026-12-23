//! Edits to the common DopBase portion of the document properties.
use super::{Edit, Result};

/// Changes to document-wide Word settings. Omitted fields keep their bytes.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
#[non_exhaustive]
pub struct DocumentSettings {
    /// Mirror the side margins on facing pages.
    pub mirror_margins: Option<bool>,
    /// Allow automatic hyphenation.
    pub auto_hyphenation: Option<bool>,
    /// Use separate odd and even page headers and footers.
    pub facing_pages: Option<bool>,
    /// Interval between automatic tab stops, in twips.
    pub default_tab_stop: Option<u16>,
}

impl Edit<'_> {
    /// Apply the selected document settings in one native operation.
    ///
    /// # Errors
    ///
    /// Returns an error for protected content, invalid DOP records, or
    /// a tab interval above 32767 twips.
    pub fn set_document_settings(&mut self, settings: DocumentSettings) -> Result<()> {
        self.inner_mut()?
            .set_document_settings(settings)
            .map_err(Into::into)
    }
}
