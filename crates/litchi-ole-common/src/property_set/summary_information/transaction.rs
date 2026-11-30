//! Source-checked PIDSI edits and reversible typed edits.

use super::super::model::{
    CodePage, Section, Value, invalid, try_clone_property_set, try_clone_string,
};
use super::model::{
    APP_NAME, AUTHOR, CHARACTER_COUNT, CODEPAGE, COMMENTS, CREATE_DTM, DOC_SECURITY,
    DocumentSecurity, EDIT_TIME, FileTime, KEYWORDS, LAST_AUTHOR, LAST_PRINTED, LAST_SAVE_DTM,
    PAGE_COUNT, REVISION_NUMBER, SUBJECT, Snapshot, TEMPLATE, THUMBNAIL, TITLE, Thumbnail,
    WORD_COUNT,
};
use super::validation::{
    effective_page, validate_changes, validate_representable, validate_text_for_page,
};
use litchi_cfb::OleError;

/// Content-free diagnostics of one property-set commit.
pub use litchi_core::edit::Diagnostics;

/// A source-bound, isolated `SummaryInformation` edit: its setters stage changes on a
/// draft section; [`Edit::commit`] validates and publishes it. Dropping the
/// edit discards it.
pub struct Edit<'source> {
    source: &'source Section,
    section: Section,
}

impl<'source> Edit<'source> {
    pub(super) fn from_snapshot(snapshot: &'source Snapshot) -> Result<Self, OleError> {
        Ok(Self {
            source: &snapshot.section,
            section: try_clone_property_set(&snapshot.section)?,
        })
    }

    /// Publishes the draft after checking the PIDSI rules for what changed.
    ///
    /// Every property the edit added or changed must satisfy its typed
    /// rule; properties kept from the source are preserved as they were
    /// read. A changed section without a `CodePage` gets the Windows-1252
    /// one its strings were read with, which [MS-OLEPS] 2.18.2 requires and
    /// which leaves those strings' bytes unchanged.
    ///
    /// # Errors
    ///
    /// Returns an error if a changed property, or the changed section as a
    /// whole, breaks a `SummaryInformation` invariant.
    pub fn commit(mut self) -> Result<Commit<'source>, OleError> {
        let changed = self.source != &self.section;
        if changed && self.section.page().is_none() {
            self.section.set_page(effective_page(&self.section));
        }
        validate_changes(&self.section, Some(self.source))?;
        Ok(Commit {
            patch: Patch {
                source: self.source,
                replacement: self.section,
            },
            diagnostics: Diagnostics::new(changed),
        })
    }

    /// Borrows the full draft for opaque or extension-specific inspection.
    #[must_use]
    pub const fn section(&self) -> &Section {
        &self.section
    }

    /// Changes the section code page after checking every existing LPSTR.
    ///
    /// # Errors
    ///
    /// Returns an error if an existing string cannot be represented by `page`,
    /// or if the section keeps an unreadable PID 0 as opaque bytes tied to
    /// its current code page.
    pub fn set_codepage(&mut self, page: CodePage) -> Result<(), OleError> {
        if self
            .section
            .opaque_dictionary
            .as_ref()
            .is_some_and(|opaque| opaque.codepage != page)
        {
            return Err(invalid(
                "SummaryInformation keeps an unreadable PID 0 in its code page; the code page cannot change",
            ));
        }
        validate_representable(&self.section, page)?;
        self.section.set_page(page);
        Ok(())
    }

    /// Sets the title using the section's code-page-aware `VT_LPSTR` form.
    ///
    /// # Errors
    ///
    /// Returns an error if the text violates the typed string constraints or
    /// cannot be represented by the section code page.
    pub fn set_title(&mut self, value: &str) -> Result<(), OleError> {
        self.set_string(TITLE, value, "SummaryInformation title")
    }

    /// Sets the subject.
    ///
    /// # Errors
    ///
    /// Returns an error if the text violates the typed string constraints or
    /// cannot be represented by the section code page.
    pub fn set_subject(&mut self, value: &str) -> Result<(), OleError> {
        self.set_string(SUBJECT, value, "SummaryInformation subject")
    }

    /// Sets the author.
    ///
    /// # Errors
    ///
    /// Returns an error if the text violates the typed string constraints or
    /// cannot be represented by the section code page.
    pub fn set_author(&mut self, value: &str) -> Result<(), OleError> {
        self.set_string(AUTHOR, value, "SummaryInformation author")
    }

    /// Sets the keywords.
    ///
    /// # Errors
    ///
    /// Returns an error if the text violates the typed string constraints or
    /// cannot be represented by the section code page.
    pub fn set_keywords(&mut self, value: &str) -> Result<(), OleError> {
        self.set_string(KEYWORDS, value, "SummaryInformation keywords")
    }

    /// Sets the comments.
    ///
    /// # Errors
    ///
    /// Returns an error if the text violates the typed string constraints or
    /// cannot be represented by the section code page.
    pub fn set_comments(&mut self, value: &str) -> Result<(), OleError> {
        self.set_string(COMMENTS, value, "SummaryInformation comments")
    }

    /// Sets the application-specific template.
    ///
    /// # Errors
    ///
    /// Returns an error if the text violates the typed string constraints or
    /// cannot be represented by the section code page.
    pub fn set_template(&mut self, value: &str) -> Result<(), OleError> {
        self.set_string(TEMPLATE, value, "SummaryInformation template")
    }

    /// Sets the last author.
    ///
    /// # Errors
    ///
    /// Returns an error if the text violates the typed string constraints or
    /// cannot be represented by the section code page.
    pub fn set_last_author(&mut self, value: &str) -> Result<(), OleError> {
        self.set_string(LAST_AUTHOR, value, "SummaryInformation last author")
    }

    /// Sets the application-specific revision number.
    ///
    /// # Errors
    ///
    /// Returns an error if the text violates the typed string constraints or
    /// cannot be represented by the section code page.
    pub fn set_revision_number(&mut self, value: &str) -> Result<(), OleError> {
        self.set_string(REVISION_NUMBER, value, "SummaryInformation revision number")
    }

    /// Sets the total editing time as an exact FILETIME.
    ///
    /// # Errors
    ///
    /// Returns an error if storing the replacement property fails.
    pub fn set_edit_time(&mut self, value: FileTime) -> Result<(), OleError> {
        self.set_value(EDIT_TIME, Value::Filetime(value.raw()))
    }

    /// Sets the most-recently-printed timestamp.
    ///
    /// # Errors
    ///
    /// Returns an error if storing the replacement property fails.
    pub fn set_last_printed(&mut self, value: FileTime) -> Result<(), OleError> {
        self.set_value(LAST_PRINTED, Value::Filetime(value.raw()))
    }

    /// Sets the document-creation timestamp.
    ///
    /// # Errors
    ///
    /// Returns an error if storing the replacement property fails.
    pub fn set_create_time(&mut self, value: FileTime) -> Result<(), OleError> {
        self.set_value(CREATE_DTM, Value::Filetime(value.raw()))
    }

    /// Sets the most-recently-saved timestamp.
    ///
    /// # Errors
    ///
    /// Returns an error if storing the replacement property fails.
    pub fn set_last_save_time(&mut self, value: FileTime) -> Result<(), OleError> {
        self.set_value(LAST_SAVE_DTM, Value::Filetime(value.raw()))
    }

    /// Sets the nonnegative page count.
    ///
    /// # Errors
    ///
    /// Returns an error if `value` does not fit the `VT_I4` representation or
    /// storing the replacement property fails.
    pub fn set_page_count(&mut self, value: u32) -> Result<(), OleError> {
        self.set_count(PAGE_COUNT, value)
    }

    /// Sets the nonnegative word count.
    ///
    /// # Errors
    ///
    /// Returns an error if `value` does not fit the `VT_I4` representation or
    /// storing the replacement property fails.
    pub fn set_word_count(&mut self, value: u32) -> Result<(), OleError> {
        self.set_count(WORD_COUNT, value)
    }

    /// Sets the nonnegative character count.
    ///
    /// # Errors
    ///
    /// Returns an error if `value` does not fit the `VT_I4` representation or
    /// storing the replacement property fails.
    pub fn set_character_count(&mut self, value: u32) -> Result<(), OleError> {
        self.set_count(CHARACTER_COUNT, value)
    }

    /// Sets an inert, bounded thumbnail clipboard payload.
    ///
    /// # Errors
    ///
    /// Returns an error if the thumbnail cannot be encoded within the typed
    /// field limits or storing its replacement fails.
    pub fn set_thumbnail(&mut self, value: Thumbnail) -> Result<(), OleError> {
        self.set_value(THUMBNAIL, value.into_value()?)
    }

    /// Sets the creating application name.
    ///
    /// # Errors
    ///
    /// Returns an error if the text violates the typed string constraints or
    /// cannot be represented by the section code page.
    pub fn set_app_name(&mut self, value: &str) -> Result<(), OleError> {
        self.set_string(APP_NAME, value, "SummaryInformation application name")
    }

    /// Sets checked document-security flags.
    ///
    /// # Errors
    ///
    /// Returns an error if storing the replacement property fails.
    pub fn set_document_security(&mut self, value: DocumentSecurity) -> Result<(), OleError> {
        self.set_value(
            DOC_SECURITY,
            Value::I4(i32::from_ne_bytes(value.bits().to_ne_bytes())),
        )
    }

    /// Removes an optional or unknown property while protecting `CodePage`.
    ///
    /// # Errors
    ///
    /// Returns an error if `identifier` is the required `CodePage` property.
    pub fn remove(&mut self, identifier: u32) -> Result<Option<Value>, OleError> {
        if identifier == CODEPAGE {
            return Err(invalid("SummaryInformation CodePage is required"));
        }
        Ok(self.section.remove(identifier))
    }

    fn set_string(&mut self, identifier: u32, value: &str, field: &str) -> Result<(), OleError> {
        let page = effective_page(&self.section);
        validate_text_for_page(value, page, field)?;
        if self.section.page().is_none() {
            self.section.set_page(page);
        }
        let text = try_clone_string(value, "SummaryInformation string")?;
        let property_value = match page {
            CodePage::Utf16Le => Value::Lpwstr(text),
            CodePage::Mbcs(_) => Value::Lpstr(text),
        };
        self.set_value(identifier, property_value)
    }

    fn set_count(&mut self, identifier: u32, value: u32) -> Result<(), OleError> {
        let count = i32::try_from(value)
            .map_err(|_conversion_error| invalid("SummaryInformation count exceeds VT_I4"))?;
        self.set_value(identifier, Value::I4(count))
    }

    fn set_value(&mut self, identifier: u32, value: Value) -> Result<(), OleError> {
        if self.section.property(identifier).is_some() {
            self.section.update(identifier, value)?;
        } else {
            self.section.add(identifier, value)?;
        }
        Ok(())
    }
}

/// A source-checked replacement for one `SummaryInformation` section.
pub struct Patch<'source> {
    source: &'source Section,
    replacement: Section,
}

impl Patch<'_> {
    /// Applies the replacement only to the exact source section used to make it.
    ///
    /// # Errors
    ///
    /// Returns an error if `source` differs from the recorded source or the
    /// replacement cannot be cloned.
    pub fn apply(&self, source: &Section) -> Result<Section, crate::Error> {
        if source != self.source {
            return Err(crate::Error::PatchConflict);
        }
        try_clone_property_set(&self.replacement).map_err(crate::Error::from)
    }

    /// Reverts the replacement only when given the exact forward result.
    ///
    /// # Errors
    ///
    /// Returns an error if `replacement` differs from the recorded replacement
    /// or the source cannot be cloned.
    pub fn revert(&self, replacement: &Section) -> Result<Section, crate::Error> {
        if replacement != &self.replacement {
            return Err(crate::Error::PatchConflict);
        }
        try_clone_property_set(self.source).map_err(crate::Error::from)
    }

    /// Returns the original source section.
    #[must_use]
    pub const fn source(&self) -> &Section {
        self.source
    }

    /// Returns the complete replacement section.
    #[must_use]
    pub const fn replacement(&self) -> &Section {
        &self.replacement
    }
}

/// The result of committing a `SummaryInformation` edit.
pub struct Commit<'source> {
    patch: Patch<'source>,
    diagnostics: Diagnostics,
}

impl<'source> Commit<'source> {
    /// The commit's content-free diagnostics: whether the typed draft
    /// differs from its source section.
    #[must_use]
    pub const fn diagnostics(&self) -> &Diagnostics {
        &self.diagnostics
    }

    /// Borrows the complete replacement section.
    #[must_use]
    pub const fn package(&self) -> &Section {
        self.patch.replacement()
    }

    /// Borrows the source-checked reversible patch.
    #[must_use]
    pub const fn patch(&self) -> &Patch<'_> {
        &self.patch
    }

    /// Consumes the commit into its replacement section.
    #[must_use]
    pub fn into_package(self) -> Section {
        self.patch.replacement
    }

    /// Consumes the commit into its source-checked patch.
    #[must_use]
    pub fn into_patch(self) -> Patch<'source> {
        self.patch
    }

    /// Consumes the commit into its replacement section and its
    /// source-checked patch (which keeps its own copy of the replacement).
    #[must_use]
    pub fn into_parts(self) -> (Section, Patch<'source>) {
        (self.patch.replacement.clone(), self.patch)
    }
}
