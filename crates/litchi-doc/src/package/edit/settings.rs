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

/// Consecutive changes to existing sections and document layout.
/// Each assignment sees the preceding ones. The group publishes a single
/// replacement section table when finished.
pub struct SectionLayouts {
    edit: Edit<'static>,
    pending: super::body_text::SectionChanges,
}

impl SectionLayouts {
    /// Start a layout group on a primary edit.
    pub fn new(edit: Edit<'static>) -> Self {
        Self {
            edit,
            pending: Default::default(),
        }
    }

    /// Stage document settings and optionally one section. Returns whether
    /// this assignment changed the staged layout.
    ///
    /// # Errors
    ///
    /// Refuses invalid values and edits to tracked or unavailable sections.
    pub fn set(
        &mut self,
        settings: DocumentSettings,
        section: Option<(super::Position, &[super::body_text::SectionValue])>,
    ) -> Result<bool> {
        self.pending
            .set(self.edit.inner_mut()?, settings, section)
            .map_err(Into::into)
    }

    /// Publish the staged layout for the owning transaction's commit.
    ///
    /// # Errors
    ///
    /// Returns a native error if the new tables cannot be stored safely.
    pub fn finish(mut self) -> Result<Edit<'static>> {
        self.pending.apply(self.edit.inner_mut()?)?;
        Ok(self.edit)
    }
}
