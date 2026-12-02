//! Serialization of [`SummaryProperties`] into property-set streams.

use super::super::binding::Binding;
use super::super::model::{CodePage, Section, Stream, try_clone_property_set};
use super::model::{Source, SummaryProperties};
use crate::Error;
use litchi_cfb::{OleError, OleWriter};

/// The `PropertySetStream.SystemIdentifier` the writers record: the
/// [MS-OSHARED] 2.3.3.1.1 `PropertySetSystemIdentifier` with `OSType` 2 (the
/// only value the structure allows) and operating-system version 10.0. The
/// value is fixed, so the bytes never depend on the machine that writes them.
pub const SYSTEM_IDENTIFIER: u32 = 0x0002_000A;

/// The serialized `\005SummaryInformation` and `\005DocumentSummaryInformation`
/// streams of a [`SummaryProperties`].
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Streams {
    summary_information: Vec<u8>,
    document_summary_information: Vec<u8>,
}

impl Streams {
    /// The `\005SummaryInformation` stream.
    #[must_use]
    pub fn summary_information(&self) -> &[u8] {
        &self.summary_information
    }

    /// The `\005DocumentSummaryInformation` stream, with the user-defined
    /// section second when there is one.
    #[must_use]
    pub fn document_summary_information(&self) -> &[u8] {
        &self.document_summary_information
    }

    /// Consumes the streams into the `\005SummaryInformation` and
    /// `\005DocumentSummaryInformation` bytes, in that order.
    #[must_use]
    pub fn into_parts(self) -> (Vec<u8>, Vec<u8>) {
        (self.summary_information, self.document_summary_information)
    }

    /// Creates both root streams in a compound file being written, moving the
    /// bytes into the writer.
    ///
    /// # Errors
    ///
    /// Returns an error if the writer refuses a stream, for example because
    /// one of that name already exists.
    pub fn write_into(self, writer: &mut OleWriter) -> Result<(), OleError> {
        let summary = Binding::SummaryInformation.name();
        writer.create_stream_owned(&[summary.as_str()], self.summary_information)?;
        let document_summary = Binding::DocumentSummaryInformation.name();
        writer.create_stream_owned(
            &[document_summary.as_str()],
            self.document_summary_information,
        )
    }
}

impl SummaryProperties {
    /// Serializes the two property-set streams, or returns `None` when
    /// [`Self::is_empty`]: a writer then writes no property stream.
    ///
    /// Both streams are version 0 with a null class identifier and the fixed
    /// [`SYSTEM_IDENTIFIER`], as [MS-OSHARED] 2.3.3.2 requires;
    /// `DocumentSummaryInformation` is always written with its code page, and
    /// carries the user-defined section second when one exists. A section
    /// read without a `CodePage` ([`Self::from_editor`]) is written with the
    /// Windows-1252 one its strings were read with, as [MS-OLEPS] 2.18.2
    /// requires.
    ///
    /// # Errors
    ///
    /// Returns an error if a section cannot be serialized (a value too large
    /// for the wire format, or an allocation failure), or if it was read from
    /// a stream that needed a content-changing repair, which would be
    /// written as if it were the source.
    pub fn to_streams(&self) -> Result<Option<Streams>, Error> {
        if self.is_empty() {
            return Ok(None);
        }
        if self.summary_source == Source::Lossy || self.document_summary_source == Source::Lossy {
            return Err(Error::lossy_property_set(
                "the properties were read from a stream that needed content-changing repairs; refusing to write them",
            ));
        }
        let (summary, document_summary, user_defined) = self.sections();
        Ok(Some(Streams {
            summary_information: serialize(summary, None)?,
            document_summary_information: serialize(document_summary, user_defined)?,
        }))
    }

    /// Serializes the property-set streams of a newly authored document.
    ///
    /// The streams are those of [`Self::to_streams`], with the
    /// `SummaryInformation` application name (`PIDSI_APPNAME`, [MS-OLEPS]
    /// 2.25.1) set to litchi ([`litchi_core::producer::NAME`]) when the
    /// properties carry none, so the document names its producer. An
    /// application name the caller set is kept. The result is therefore
    /// never `None`.
    ///
    /// # Errors
    ///
    /// Returns the errors of [`Self::to_streams`].
    pub fn to_authored_streams(&self) -> Result<Option<Streams>, Error> {
        if self.summary_information().app_name().is_some() {
            return self.to_streams();
        }
        let mut authored = self.clone();
        authored.edit_summary_information(|edit| edit.set_app_name(litchi_core::producer::NAME))?;
        authored.to_streams()
    }
}

fn serialize(first: &Section, second: Option<&Section>) -> Result<Vec<u8>, Error> {
    let mut stream = Stream::new(with_codepage(first)?);
    stream.system_identifier = SYSTEM_IDENTIFIER;
    if let Some(section) = second {
        stream.add_section(with_codepage(section)?)?;
    }
    stream.to_bytes_read_back()
}

/// A copy of `section` carrying a `CodePage`: Windows-1252, the page a
/// section without one was read with, when it has none.
fn with_codepage(section: &Section) -> Result<Section, OleError> {
    let mut copy = try_clone_property_set(section)?;
    if copy.page().is_none() {
        copy.set_page(CodePage::WINDOWS_1252);
    }
    Ok(copy)
}
