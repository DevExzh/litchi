//! CFB/package integration and metadata projection for Property Sets.

use super::super::binding::Binding;
use super::super::model::{
    DOCUMENT_SUMMARY_INFORMATION_FMTID, Metadata, SUMMARY_INFORMATION_FMTID, Section, Stream,
    Value, invalid, try_clone_property_value, try_clone_string, try_vec_with_capacity,
};
use super::binary::{filetime_to_date, filetime_to_duration};
use super::support::allocation;
use crate::Error;
use crate::leniency::{StreamDefect, ToleranceReport};
use litchi_cfb::{OleError, OleFile, SharedOleFile};
use std::io::{Read, Seek};

/// Read and project OLE Property Set streams from an opened compound file.
///
/// This is an extension trait because the CFB container owns `OleFile`.
pub trait PropertySetReader {
    /// Parse standard `SummaryInformation` and `DocumentSummaryInformation` metadata.
    ///
    /// This is a projection: the streams are parsed with the
    /// reference-compatible repairs of [`Stream::parse`], and the parsed
    /// streams' [`Stream::tolerance_report`]s are not returned. The format
    /// readers record those repairs themselves — the DOC, PPT and XLS opens
    /// fold [`Self::property_set_stream`]'s reports into their document
    /// reports — so call this only next to such an owner, or parse the
    /// streams with [`Self::property_set_stream`] to enumerate the repairs.
    ///
    /// # Errors
    ///
    /// Returns an error if a present standard stream cannot be read from the
    /// container, a stream exceeds a parser safety limit or allocation fails,
    /// or its metadata cannot be projected. A stream that is present but not
    /// a readable property set contributes no fields;
    /// [`Self::metadata_with_report`] records it, and
    /// [`Self::property_set_stream`] reports why.
    fn get_metadata(&mut self) -> Result<Metadata, Error> {
        Ok(self.metadata_with_report()?.0)
    }

    /// [`Self::get_metadata`] over the standard streams the container can
    /// read: a stream it left unreadable (its own sector chain is broken)
    /// contributes no fields, so the other stream's properties are kept.
    /// The `SummaryInformation` stream supplies the summary properties and
    /// the `DocumentSummaryInformation` stream the document-summary and
    /// user-defined ones, independently.
    ///
    /// An implementation that cannot tell such a stream returns
    /// [`Self::get_metadata`].
    ///
    /// # Errors
    ///
    /// As [`Self::get_metadata`], except for an unreadable stream.
    fn readable_metadata(&mut self) -> Result<Metadata, Error> {
        self.get_metadata()
    }

    /// [`Self::get_metadata`] together with what the read repaired: every
    /// parsed stream's [`Stream::tolerance_report`], and, for a
    /// `SummaryInformation` ([MS-OLEPS] 2.25.1) or
    /// `DocumentSummaryInformation` ([MS-OSHARED] 2.3.3.2.2) stream that is
    /// present but not a readable [MS-OLEPS] 2.21 `PropertySetStream`, a
    /// [`StreamDefect::UnreadableSummaryInformation`] or
    /// [`StreamDefect::UnreadableDocumentSummaryInformation`] entry.
    ///
    /// # Errors
    ///
    /// As [`Self::get_metadata`].
    fn metadata_with_report(&mut self) -> Result<(Metadata, ToleranceReport), Error> {
        project_metadata(|binding| split_read(self.property_set(binding)))
    }

    /// Parse a standard or GUID-derived Property Set binding, applying and
    /// recording (in [`Stream::tolerance_report`]) the reference-compatible
    /// repairs of [`Stream::parse`].
    ///
    /// # Errors
    ///
    /// Returns an error if the bound stream cannot be opened or is not a valid
    /// Property Set stream.
    fn property_set(&mut self, binding: Binding) -> Result<Stream, Error> {
        let name = binding.name();
        self.property_set_stream(&[name.as_str()])
    }

    /// Parse a Property Set stream at path, applying and recording (in
    /// [`Stream::tolerance_report`]) the reference-compatible repairs of
    /// [`Stream::parse`].
    ///
    /// # Errors
    ///
    /// Returns an error if the stream cannot be opened or is not a valid
    /// Property Set stream.
    fn property_set_stream(&mut self, path: &[&str]) -> Result<Stream, Error>;
}

/// Read property sets through an immutable positional CFB view.
///
/// [`PropertySetReader`] predates [`SharedOleFile`] and keeps its mutable
/// receiver for compatibility with cursor-backed [`OleFile`] callers. A
/// shared CFB view has no cursor to mutate, so this additive trait exposes the
/// same checked metadata projection without requiring an `Arc` unwrap or a
/// second eager CFB parse.
pub trait SharedPropertySetReader {
    /// Parse standard `SummaryInformation` and `DocumentSummaryInformation`
    /// metadata from the positional source.
    ///
    /// This is a projection: the streams are parsed with the
    /// reference-compatible repairs of [`Stream::parse`], and the parsed
    /// streams' [`Stream::tolerance_report`]s are not returned. The format
    /// readers record those repairs themselves — the DOC, PPT and XLS opens
    /// fold [`Self::property_set_stream`]'s reports into their document
    /// reports — so call this only next to such an owner, or parse the
    /// streams with [`Self::property_set_stream`] to enumerate the repairs.
    ///
    /// # Errors
    ///
    /// Returns an error if a present standard stream cannot be read from the
    /// container, a stream exceeds a parser safety limit or allocation fails,
    /// or its metadata cannot be projected. A stream that is present but not
    /// a readable property set contributes no fields;
    /// [`Self::metadata_with_report`] records it, and
    /// [`Self::property_set_stream`] reports why.
    fn get_metadata(&self) -> Result<Metadata, Error> {
        Ok(self.metadata_with_report()?.0)
    }

    /// [`Self::get_metadata`] over the standard streams the container can
    /// read: a stream it left unreadable (its own sector chain is broken)
    /// contributes no fields, so the other stream's properties are kept.
    /// The `SummaryInformation` stream supplies the summary properties and
    /// the `DocumentSummaryInformation` stream the document-summary and
    /// user-defined ones, independently.
    ///
    /// An implementation that cannot tell such a stream returns
    /// [`Self::get_metadata`].
    ///
    /// # Errors
    ///
    /// As [`Self::get_metadata`], except for an unreadable stream.
    fn readable_metadata(&self) -> Result<Metadata, Error> {
        self.get_metadata()
    }

    /// [`Self::get_metadata`] together with what the read repaired, as
    /// [`PropertySetReader::metadata_with_report`] describes: the parsed
    /// streams' repairs, and an entry for a `SummaryInformation` or
    /// `DocumentSummaryInformation` stream that is not a readable
    /// [MS-OLEPS] 2.21 `PropertySetStream`.
    ///
    /// # Errors
    ///
    /// As [`Self::get_metadata`].
    fn metadata_with_report(&self) -> Result<(Metadata, ToleranceReport), Error> {
        project_metadata(|binding| split_read(self.property_set(binding)))
    }

    /// Parse a standard or GUID-derived Property Set binding, applying and
    /// recording (in [`Stream::tolerance_report`]) the reference-compatible
    /// repairs of [`Stream::parse`].
    ///
    /// # Errors
    ///
    /// Returns an error if the bound stream cannot be opened or is not a valid
    /// Property Set stream.
    fn property_set(&self, binding: Binding) -> Result<Stream, Error> {
        let name = binding.name();
        self.property_set_stream(&[name.as_str()])
    }

    /// Parse a Property Set stream at path, applying and recording (in
    /// [`Stream::tolerance_report`]) the reference-compatible repairs of
    /// [`Stream::parse`].
    ///
    /// # Errors
    ///
    /// Returns an error if the stream cannot be opened or is not a valid
    /// Property Set stream.
    fn property_set_stream(&self, path: &[&str]) -> Result<Stream, Error>;
}

impl<R: Read + Seek> PropertySetReader for OleFile<R> {
    fn readable_metadata(&mut self) -> Result<Metadata, Error> {
        project_metadata(|binding| {
            let name = binding.name();
            if self.check_stream_readable(&[name.as_str()]).is_err() {
                return Ok(None);
            }
            Ok(present(self.open_stream(&[name.as_str()]))?.map(|data| Stream::parse(&data)))
        })
        .map(|(metadata, _)| metadata)
    }

    fn metadata_with_report(&mut self) -> Result<(Metadata, ToleranceReport), Error> {
        project_metadata(|binding| {
            let name = binding.name();
            Ok(present(self.open_stream(&[name.as_str()]))?.map(|data| Stream::parse(&data)))
        })
    }

    /// Parse a Property Set stream at path, applying and recording (in
    /// [`Stream::tolerance_report`]) the reference-compatible repairs of
    /// [`Stream::parse`].
    fn property_set_stream(&mut self, path: &[&str]) -> Result<Stream, Error> {
        let data = self.open_stream(path)?;
        Ok(Stream::parse(&data)?)
    }
}

impl SharedPropertySetReader for SharedOleFile {
    fn readable_metadata(&self) -> Result<Metadata, Error> {
        project_metadata(|binding| {
            let name = binding.name();
            if self.check_stream_readable(&[name.as_str()]).is_err() {
                return Ok(None);
            }
            Ok(present(self.open_stream(&[name.as_str()]))?.map(|data| Stream::parse(&data)))
        })
        .map(|(metadata, _)| metadata)
    }

    fn metadata_with_report(&self) -> Result<(Metadata, ToleranceReport), Error> {
        project_metadata(|binding| {
            let name = binding.name();
            Ok(present(self.open_stream(&[name.as_str()]))?.map(|data| Stream::parse(&data)))
        })
    }

    fn property_set_stream(&self, path: &[&str]) -> Result<Stream, Error> {
        let data = self.open_stream(path)?;
        Ok(Stream::parse(&data)?)
    }
}

/// One metadata stream as the projection sees it: `Err` for a container
/// failure, `None` when the stream is absent, and otherwise its parse.
type StreamRead = Result<Option<Result<Stream, OleError>>, Error>;

fn project_metadata<F>(mut read: F) -> Result<(Metadata, ToleranceReport), Error>
where
    F: FnMut(Binding) -> StreamRead,
{
    let mut metadata = Metadata::default();
    let mut report = ToleranceReport::default();
    if let Some(stream) = readable_stream(
        read(Binding::SummaryInformation)?,
        StreamDefect::UnreadableSummaryInformation,
        &mut report,
    )? && let Some(section) = stream.section(SUMMARY_INFORMATION_FMTID)
    {
        extract_summary_info(&mut metadata, section)?;
    }
    if let Some(stream) = readable_stream(
        read(Binding::DocumentSummaryInformation)?,
        StreamDefect::UnreadableDocumentSummaryInformation,
        &mut report,
    )? {
        if let Some(section) = stream.section(DOCUMENT_SUMMARY_INFORMATION_FMTID) {
            extract_document_summary_info(&mut metadata, section)?;
        }
        for custom_section in stream
            .sections
            .iter()
            .filter(|section| section.format_identifier != DOCUMENT_SUMMARY_INFORMATION_FMTID)
        {
            metadata
                .custom_properties
                .try_reserve(custom_section.dictionary.len())
                .map_err(|source| allocation("custom properties", source))?;
            for (property_name, property_value) in custom_section.named_properties() {
                if metadata.custom_properties.contains_key(property_name) {
                    return Err(invalid(format!(
                        "Duplicate custom property name '{property_name}'"
                    ))
                    .into());
                }
                let owned_name = try_clone_string(property_name, "custom property name")?;
                let owned_value = try_clone_property_value(property_value)?;
                metadata.custom_properties.insert(owned_name, owned_value);
            }
        }
    }
    Ok((metadata, report))
}

/// A metadata stream for projection: `None` when it is absent, or present
/// but not a readable property set, which is recorded as `unreadable`.
///
/// Metadata is a projection over the document, so one unreadable stream
/// costs only its own fields: the other stream is still read, and opening the
/// document does not fail over it. [`PropertySetReader::property_set_stream`]
/// still reports the parse failure to a caller that asks for the stream.
/// Only grammar errors ([`OleError::InvalidFormat`]) are read past;
/// allocation failures and safety limits ([`OleError::Allocation`],
/// [`OleError::LimitExceeded`]) propagate.
pub(crate) fn readable_stream(
    read: Option<Result<Stream, OleError>>,
    unreadable: StreamDefect,
    report: &mut ToleranceReport,
) -> Result<Option<Stream>, OleError> {
    match read {
        None => Ok(None),
        Some(Ok(stream)) => {
            report.append(stream.tolerance_report());
            Ok(Some(stream))
        },
        Some(Err(OleError::InvalidFormat(_))) => {
            report.record(unreadable, 0);
            Ok(None)
        },
        Some(Err(error)) => Err(error),
    }
}

/// Splits a combined open-and-parse result for a reader that does not
/// expose the two steps: a missing stream is absent, a grammar error is the
/// parse's, and anything else is a container failure.
fn split_read(read: Result<Stream, Error>) -> StreamRead {
    match read {
        Ok(stream) => Ok(Some(Ok(stream))),
        Err(Error::Cfb(OleError::StreamNotFound)) => Ok(None),
        Err(Error::Cfb(OleError::InvalidFormat(message))) => {
            Ok(Some(Err(OleError::InvalidFormat(message))))
        },
        Err(error) => Err(error),
    }
}

/// A container read with a missing stream mapped to `None`.
fn present(read: Result<Vec<u8>, OleError>) -> Result<Option<Vec<u8>>, Error> {
    match read {
        Ok(data) => Ok(Some(data)),
        Err(OleError::StreamNotFound) => Ok(None),
        Err(error) => Err(error.into()),
    }
}

pub(super) fn try_path_refs(path: &[String]) -> Result<Vec<&str>, OleError> {
    let mut refs = try_vec_with_capacity(path.len(), "property-set stream path")?;
    refs.extend(path.iter().map(String::as_str));
    Ok(refs)
}

fn extract_summary_info(metadata: &mut Metadata, section: &Section) -> Result<(), OleError> {
    if let Some(codepage) = section.codepage {
        metadata.codepage = Some(u32::from(codepage.id()));
    }
    metadata.title = extract_string(section.property(2))?;
    metadata.subject = extract_string(section.property(3))?;
    metadata.author = extract_string(section.property(4))?;
    metadata.keywords = extract_string(section.property(5))?;
    metadata.comments = extract_string(section.property(6))?;
    metadata.template = extract_string(section.property(7))?;
    metadata.last_saved_by = extract_string(section.property(8))?;
    metadata.revision_number = extract_string(section.property(9))?;
    if let Some(Value::Filetime(value)) = section.property(10) {
        metadata.edit_time = filetime_to_duration(*value);
    }
    if let Some(Value::Filetime(value)) = section.property(11) {
        metadata.last_printed_time = filetime_to_date(*value);
    }
    if let Some(Value::Filetime(value)) = section.property(12) {
        metadata.create_time = filetime_to_date(*value);
    }
    if let Some(Value::Filetime(value)) = section.property(13) {
        metadata.last_saved_time = filetime_to_date(*value);
    }
    metadata.num_pages = section.property(14).and_then(nonnegative_i4);
    metadata.num_words = section.property(15).and_then(nonnegative_i4);
    metadata.num_chars = section.property(16).and_then(nonnegative_i4);
    metadata.creating_application = extract_string(section.property(18))?;
    if let Some(Value::I4(value)) = section.property(19) {
        metadata.security = Some(u32::from_ne_bytes(value.to_ne_bytes()));
    }
    Ok(())
}

fn extract_document_summary_info(
    metadata: &mut Metadata,
    section: &Section,
) -> Result<(), OleError> {
    if metadata.codepage.is_none() {
        metadata.codepage = section.codepage.map(|page| u32::from(page.id()));
    }
    metadata.category = extract_string(section.property(2))?;
    metadata.manager = extract_string(section.property(14))?;
    metadata.company = extract_string(section.property(15))?;
    Ok(())
}

fn extract_string(candidate: Option<&Value>) -> Result<Option<String>, OleError> {
    let Some(property) = candidate else {
        return Ok(None);
    };
    if let Value::Bstr(text) | Value::Lpstr(text) | Value::Lpwstr(text) = property {
        Ok(Some(try_clone_string(text, "metadata string")?))
    } else {
        Ok(None)
    }
}

fn nonnegative_i4(property: &Value) -> Option<u32> {
    if let Value::I4(count) = property {
        u32::try_from(*count).ok()
    } else {
        None
    }
}
