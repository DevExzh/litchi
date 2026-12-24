//! XML reference decoding shared by OPC and its optional signature provider.

use quick_xml::events::BytesRef;
use std::fmt;

/// Failure to resolve one XML entity or character reference.
#[derive(Debug, PartialEq, Eq)]
pub enum ReferenceError {
    /// The reference could not be decoded or parsed.
    Malformed(String),
    /// The name was not one of the five predefined XML entities.
    Unsupported(String),
}

impl ReferenceError {
    /// Return the message for readers with a single XML error category.
    #[must_use]
    pub fn into_message(self) -> String {
        match self {
            Self::Malformed(message) | Self::Unsupported(message) => message,
        }
    }
}

impl fmt::Display for ReferenceError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::Malformed(message) | Self::Unsupported(message) => f.write_str(message),
        }
    }
}

impl std::error::Error for ReferenceError {}

/// Decode a numeric character reference or a predefined XML entity.
///
/// # Errors
///
/// Returns an error for malformed references and unknown names.
pub fn decode_xml_reference(reference: &BytesRef<'_>) -> Result<String, ReferenceError> {
    if let Some(c) = reference
        .resolve_char_ref()
        .map_err(|error| ReferenceError::Malformed(error.to_string()))?
    {
        return Ok(c.to_string());
    }
    let name = reference
        .decode()
        .map_err(|error| ReferenceError::Malformed(error.to_string()))?;
    quick_xml::escape::resolve_xml_entity(&name)
        .map(str::to_owned)
        .ok_or_else(|| {
            ReferenceError::Unsupported(format!("unsupported XML entity reference '&{name};'"))
        })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn predefined_numeric_and_invalid_references() {
        for (name, expected) in [
            ("amp", "&"),
            ("lt", "<"),
            ("gt", ">"),
            ("quot", "\""),
            ("apos", "'"),
            ("#9", "\t"),
            ("#x1F600", "😀"),
        ] {
            assert_eq!(
                decode_xml_reference(&BytesRef::new(name)).as_deref(),
                Ok(expected)
            );
        }
        assert!(matches!(
            decode_xml_reference(&BytesRef::new("#xD800")),
            Err(ReferenceError::Malformed(_))
        ));
        assert_eq!(
            decode_xml_reference(&BytesRef::new("unknown")),
            Err(ReferenceError::Unsupported(
                "unsupported XML entity reference '&unknown;'".into()
            ))
        );
    }
}
