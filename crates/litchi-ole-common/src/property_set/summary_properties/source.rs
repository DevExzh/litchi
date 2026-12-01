//! [`SummaryProperties`] over the property-set streams of an existing
//! compound file.
//!
//! A metadata transaction on an opened document reads the three sections
//! through the shared [`Edit`], edits them as [`SummaryProperties`], and
//! stages back only the sections that changed. An unchanged section is never
//! re-serialized, so an exact no-op leaves the editor without a staged stream
//! and [`Edit::finish`] returns the source bytes.
//!
//! A source stream that is not a readable property set reads as absent and
//! is recorded in [`SummaryProperties::tolerance_report`], so an edit of
//! another stream (the title in `SummaryInformation` beside an unreadable
//! `DocumentSummaryInformation`) is not refused over it. The read is
//! remembered: [`SummaryProperties::stage_changes`] refuses any change to an
//! unreadable stream, or to one read with a content-changing repair, so the
//! editor never overwrites content it could not read exactly. Allocation
//! failures and parser safety limits are errors, not unreadable streams.

use super::super::binding::Binding;
use super::super::codec::{Edit, readable_stream};
use super::super::model::{
    DOCUMENT_SUMMARY_INFORMATION_FMTID, Guid, SUMMARY_INFORMATION_FMTID, Section, Stream,
    USER_DEFINED_PROPERTIES_FMTID, invalid,
};
use super::model::{Source, SummaryProperties};
use crate::Error;
use crate::leniency::{StreamDefect, ToleranceReport};

impl SummaryProperties {
    /// Reads the current properties of the compound file an editor holds.
    ///
    /// See [`Self::from_sections`] for how missing and blank sections read.
    /// A stream that is present but not a readable property set reads as
    /// absent and is recorded in [`Self::tolerance_report`].
    ///
    /// # Errors
    ///
    /// Returns an error if a stream exceeds a parser safety limit, an
    /// allocation fails, or a present standard section is not structurally
    /// valid.
    pub fn from_editor(editor: &Edit) -> Result<Self, Error> {
        let mut report = ToleranceReport::default();
        let (summary, summary_source) = read_source(
            editor,
            Binding::SummaryInformation,
            StreamDefect::UnreadableSummaryInformation,
            &mut report,
        )?;
        let (document_summary, document_summary_source) = read_source(
            editor,
            Binding::DocumentSummaryInformation,
            StreamDefect::UnreadableDocumentSummaryInformation,
            &mut report,
        )?;
        let mut properties = Self::from_sections(
            section(&summary, SUMMARY_INFORMATION_FMTID),
            section(&document_summary, DOCUMENT_SUMMARY_INFORMATION_FMTID),
            section(&document_summary, USER_DEFINED_PROPERTIES_FMTID),
        )?;
        properties.summary_source = summary_source;
        properties.document_summary_source = document_summary_source;
        properties.tolerance = report;
        Ok(properties)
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
    /// Returns an error if a changed section belongs to a stream `base` read
    /// as unreadable or with a content-changing repair, or if the editor
    /// refuses a replacement. Either way nothing is staged: the editor's
    /// staged streams are what they were before the call.
    pub fn stage_changes(&self, base: &Self, editor: &mut Edit) -> Result<bool, Error> {
        let saved = editor.save_staged()?;
        let staged = self.stage_changes_into(base, editor);
        if staged.is_err() {
            editor.restore_staged(saved);
        }
        staged
    }

    fn stage_changes_into(&self, base: &Self, editor: &mut Edit) -> Result<bool, Error> {
        let (summary, document_summary, user_defined) = self.sections();
        let (base_summary, base_document_summary, base_user_defined) = base.sections();
        // Refuse before anything is staged, whatever a second parse of the
        // stream would do.
        if summary != base_summary {
            require_writable(base.summary_source, Binding::SummaryInformation)?;
        }
        if document_summary != base_document_summary || user_defined != base_user_defined {
            require_writable(
                base.document_summary_source,
                Binding::DocumentSummaryInformation,
            )?;
        }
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

fn section(stream: &Option<Stream>, format_identifier: Guid) -> Option<&Section> {
    stream
        .as_ref()
        .and_then(|stream| stream.section(format_identifier))
}

/// Reads one source stream through `editor`, recording how it was read.
fn read_source(
    editor: &Edit,
    kind: Binding,
    unreadable: StreamDefect,
    report: &mut ToleranceReport,
) -> Result<(Option<Stream>, Source), Error> {
    let parsed = editor.stream_data(kind).map(Stream::parse);
    let present = parsed.is_some();
    let stream = readable_stream(parsed, unreadable, report)?;
    let source = match &stream {
        None if present => Source::Unreadable,
        Some(stream) if !stream.tolerance_report().preserves_content() => Source::Lossy,
        _ => Source::Writable,
    };
    Ok((stream, source))
}

/// Refuses a change to a stream that was not read exactly: a lossy read is
/// a typed content refusal, and a stream that is not a property set at all
/// is reported as malformed.
fn require_writable(source: Source, kind: Binding) -> Result<(), Error> {
    let summary = kind == Binding::SummaryInformation;
    match source {
        Source::Writable => Ok(()),
        Source::Lossy => Err(Error::lossy_property_set(if summary {
            "the SummaryInformation stream was read with content-changing repairs; refusing to rewrite it"
        } else {
            "the DocumentSummaryInformation stream was read with content-changing repairs; refusing to rewrite it"
        })),
        Source::Unreadable => Err(invalid(if summary {
            "the SummaryInformation stream is not a readable property set; refusing to replace it"
        } else {
            "the DocumentSummaryInformation stream is not a readable property set; refusing to replace it"
        })
        .into()),
    }
}
