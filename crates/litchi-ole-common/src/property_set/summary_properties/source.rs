//! [`SummaryProperties`] over the property-set streams of an existing
//! compound file.
//!
//! A metadata transaction on an opened document reads the three sections
//! through the shared [`Edit`], edits them as [`SummaryProperties`], and
//! stages back only the sections that changed. An unchanged section is never
//! re-serialized, so an exact no-op leaves the editor without a staged stream
//! and [`Edit::finish`] returns the source bytes.
//!
//! A source stream that is not a readable property set reads as absent, so
//! an edit of another stream (the title in `SummaryInformation` beside an
//! unreadable `DocumentSummaryInformation`) is not refused over it; staging a
//! change into the unreadable stream itself still fails with its parse error,
//! because the editor will not overwrite content it could not read.

use super::super::binding::Binding;
use super::super::codec::Edit;
use super::super::model::Section;
use super::model::SummaryProperties;
use crate::Error;
use litchi_cfb::OleError;

impl SummaryProperties {
    /// Reads the current properties of the compound file an editor holds.
    ///
    /// See [`Self::from_sections`] for how missing and blank sections read.
    ///
    /// # Errors
    ///
    /// Returns an error if a stream cannot be read from the container or a
    /// present standard section is not structurally valid.
    pub fn from_editor(editor: &Edit) -> Result<Self, Error> {
        let summary = readable_section(editor.property_set(Binding::SummaryInformation))?;
        let document_summary =
            readable_section(editor.property_set(Binding::DocumentSummaryInformation))?;
        let user_defined = readable_section(editor.property_set(Binding::UserDefinedProperties))?;
        Ok(Self::from_sections(
            summary.as_ref(),
            document_summary.as_ref(),
            user_defined.as_ref(),
        )?)
    }

    /// Stages into `editor` every section of `self` that differs from `base`,
    /// the value [`Self::from_editor`] read from the same editor.
    ///
    /// A user-defined section that `self` dropped is removed from the
    /// `DocumentSummaryInformation` stream; a stream the source lacked is
    /// created with its code page. Returns whether anything was staged.
    ///
    /// # Errors
    ///
    /// Returns an error if the editor refuses a replacement (for example a
    /// source stream whose read repair would not preserve its content).
    pub fn stage_changes(&self, base: &Self, editor: &mut Edit) -> Result<bool, Error> {
        let (summary, document_summary, user_defined) = self.sections();
        let (base_summary, base_document_summary, base_user_defined) = base.sections();
        let mut changed = false;
        if summary != base_summary {
            editor.replace(
                Binding::SummaryInformation,
                super::super::model::try_clone_property_set(summary)?,
            )?;
            changed = true;
        }
        if document_summary != base_document_summary {
            editor.replace(
                Binding::DocumentSummaryInformation,
                super::super::model::try_clone_property_set(document_summary)?,
            )?;
            changed = true;
        }
        if user_defined != base_user_defined {
            match user_defined {
                Some(section) => {
                    editor.replace(
                        Binding::UserDefinedProperties,
                        super::super::model::try_clone_property_set(section)?,
                    )?;
                },
                None => {
                    editor.remove(Binding::UserDefinedProperties)?;
                },
            }
            changed = true;
        }
        Ok(changed)
    }
}

/// A section the editor read, or `None` when its stream is absent or not a
/// readable property set (see the module documentation).
fn readable_section(read: Result<Option<Section>, Error>) -> Result<Option<Section>, Error> {
    match read {
        Err(Error::Cfb(OleError::InvalidFormat(_))) => Ok(None),
        other => other,
    }
}
