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
    /// Track new revisions.
    pub track_revisions: Option<bool>,
    /// Place the binding gutter at the top.
    pub gutter_at_top: Option<bool>,
    /// Print folded booklets.
    pub book_fold_printing: Option<bool>,
    /// Embed TrueType fonts on save.
    pub embed_fonts: Option<bool>,
    /// Include system fonts when embedding.
    pub embed_system_fonts: Option<bool>,
    /// Embed only characters used in the document.
    pub save_subset_fonts: Option<bool>,
    /// Display the page background in print layout.
    pub display_background_shape: Option<bool>,
    /// Filter personal information when saving.
    pub remove_personal_information: Option<bool>,
    /// Remove dates and times on annotations.
    pub remove_date_and_time: Option<bool>,
    /// Print only form data.
    pub print_forms_data: Option<bool>,
    /// East Asian compression, from none to punctuation and kana.
    pub char_spacing_control: Option<u8>,
}

impl Edit<'_> {
    /// Stage consecutive section breaks as one reversible story edit.
    ///
    /// # Errors
    /// Refuses an unavailable section table or an uneditable document.
    pub fn section_breaks(&mut self) -> Result<super::body_text::SectionBreaks<'_>> {
        self.inner_mut()?.section_breaks().map_err(Into::into)
    }

    /// Append a break and return the position of the section it ends.
    /// Its page setup starts as a copy of the final section's.
    ///
    /// # Errors
    ///
    /// Refuses protected or tracked content and changes to shared note settings.
    pub fn append_section(
        &mut self,
        values: &[super::body_text::SectionValue],
    ) -> Result<super::Position> {
        self.inner_mut()?.append_section(values).map_err(Into::into)
    }

    /// Split the final section immediately before the specified paragraph mark.
    ///
    /// # Errors
    ///
    /// Refuses positions outside the final section and tracked or protected content.
    pub fn split_section(
        &mut self,
        position: super::Position,
        values: &[super::body_text::SectionValue],
    ) -> Result<super::Position> {
        let cp = self.body_paragraph_range(position)?.end();
        self.inner_mut()?
            .split_section(cp, values)
            .map_err(Into::into)
    }

    /// Remove the break ending a section. Its text joins the following section.
    ///
    /// # Errors
    ///
    /// Refuses the final section, protected or tracked text and anchored stories.
    pub fn remove_section_break(&mut self, section: super::Position) -> Result<()> {
        self.inner_mut()?
            .change_section_break(section, None)
            .map_err(Into::into)
    }

    /// Move a break to a main-story character position at a paragraph boundary.
    /// The end of the story places the break before the final mark.
    ///
    /// # Errors
    ///
    /// Refuses the final section, invalid positions and unsafe changes to stories.
    pub fn move_section_break(&mut self, section: super::Position, gap: u32) -> Result<()> {
        self.inner_mut()?
            .change_section_break(section, Some(gap))
            .map_err(Into::into)
    }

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
