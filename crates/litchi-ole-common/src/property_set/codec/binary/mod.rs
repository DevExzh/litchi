//! Binary MS-OLEPS stream and VARIANT codec facade.

mod composite;
#[cfg(test)]
mod composite_tests;
mod semantic;
#[cfg(test)]
mod tests;
mod validation;
mod wire;

use super::super::model::Stream;
use super::super::model::Value;
use litchi_cfb::OleError;

pub(crate) use semantic::{filetime_to_date, filetime_to_duration};
pub(crate) use wire::Repairs;

impl Stream {
    /// Parse a complete Property Set stream with section-local bounds.
    ///
    /// # Errors
    ///
    /// Returns an error if `data` is malformed, exceeds parser limits, or does
    /// not satisfy the Property Set semantic constraints.
    pub fn parse(data: &[u8]) -> Result<Self, OleError> {
        validation::parse_stream(data)
    }

    /// Serializes this stream in the canonical Property Set binary format.
    ///
    /// # Errors
    ///
    /// Returns an error if the stream violates serialization constraints, a
    /// length cannot be represented on the wire, or allocating output fails.
    pub fn to_bytes(&self) -> Result<Vec<u8>, OleError> {
        validation::serialize_stream(self)
    }

    /// Serializes this stream while refusing any canonical output larger than
    /// the caller's CONTENTS ceiling.  The size preflight runs before the
    /// encoder retains payload bytes, and the same ceiling remains active on
    /// every bounded output sink during serialization.
    pub(crate) fn to_bytes_with_limit(&self, maximum: u64) -> Result<Vec<u8>, OleError> {
        validation::serialize_stream_with_limit(self, maximum)
    }

    /// Serializes this stream for writing into a file and checks that the
    /// bytes read back as written: they parse without a content-changing
    /// repair, hold the same sections, property identifiers, names and
    /// code pages, and serialize to the same bytes again.
    ///
    /// Property sets litchi writes must stay readable by litchi; kept opaque
    /// bytes (an unreadable PID 0) are padded on the wire and could
    /// otherwise read back as something else.
    ///
    /// # Errors
    ///
    /// A serialization error, or an
    /// [`UnsupportedContent`](litchi_core::edit::RefusalKind::UnsupportedContent)
    /// refusal when the bytes would not read back as written.
    pub(crate) fn to_bytes_read_back(&self) -> Result<Vec<u8>, crate::Error> {
        self.to_bytes_read_back_with(Self::to_bytes)
    }

    /// [`Self::to_bytes_read_back`] with `serialize` producing the bytes,
    /// such as a size-limited serialization.
    pub(crate) fn to_bytes_read_back_with(
        &self,
        serialize: impl Fn(&Self) -> Result<Vec<u8>, OleError>,
    ) -> Result<Vec<u8>, crate::Error> {
        let bytes = serialize(self)?;
        let reread = match Self::parse(&bytes) {
            Ok(reread) => reread,
            Err(error @ OleError::Allocation { .. }) => return Err(error.into()),
            Err(_) => {
                return Err(crate::Error::property_set_not_read_back(
                    "the serialized property set would not read back as written (it does not parse); refusing to write it",
                ));
            },
        };
        if !reread.tolerance_report().preserves_content() {
            return Err(crate::Error::property_set_not_read_back(
                "the serialized property set would not read back as written (it needs a content-changing repair); refusing to write it",
            ));
        }
        if !same_structure(self, &reread) {
            return Err(crate::Error::property_set_not_read_back(
                "the serialized property set would not read back as written (its sections differ); refusing to write it",
            ));
        }
        if serialize(&reread)? != bytes {
            return Err(crate::Error::property_set_not_read_back(
                "the serialized property set would not read back as written (it does not serialize to the same bytes); refusing to write it",
            ));
        }
        Ok(bytes)
    }
}

/// Whether two streams hold the same sections with the same property
/// identifiers, names, code pages and opaque PID 0 presence.
fn same_structure(written: &Stream, reread: &Stream) -> bool {
    written.version == reread.version
        && written.sections.len() == reread.sections.len()
        && written
            .sections
            .iter()
            .zip(&reread.sections)
            .all(|(written, reread)| {
                written.format_identifier == reread.format_identifier
                    && written.codepage == reread.codepage
                    && written.dictionary == reread.dictionary
                    && written.opaque_dictionary.is_some() == reread.opaque_dictionary.is_some()
                    && written.properties.len() == reread.properties.len()
                    && written
                        .properties
                        .keys()
                        .all(|identifier| reread.properties.contains_key(identifier))
            })
}

#[cfg(test)]
pub(crate) fn parse_typed_property(
    data: &[u8],
    codepage: u16,
    property_offset: usize,
) -> Result<Value, OleError> {
    semantic::parse_typed_property(data, codepage, property_offset)
}

pub(crate) fn parse_non_simple_stream(data: &[u8]) -> Result<Stream, OleError> {
    validation::parse_non_simple_stream(data)
}

pub(crate) fn parse_typed_property_for_property(
    data: &[u8],
    codepage: u16,
    property_offset: usize,
    property_identifier: u32,
) -> Result<(Value, Repairs), OleError> {
    semantic::parse_typed_property_for_property(
        data,
        codepage,
        property_offset,
        property_identifier,
    )
}

pub(crate) fn parse_typed_property_for_non_simple_property(
    data: &[u8],
    codepage: u16,
    property_offset: usize,
    property_identifier: u32,
) -> Result<(Value, Repairs), OleError> {
    semantic::parse_typed_property_for_non_simple_property(
        data,
        codepage,
        property_offset,
        property_identifier,
    )
}
