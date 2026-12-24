use super::NameError;

pub(crate) fn validate_ncname(value: &str) -> Result<(), NameError> {
    if is_ncname(value) {
        Ok(())
    } else {
        Err(NameError::InvalidNcName(value.to_owned()))
    }
}

/// Return whether value follows the XML 1.0 Fifth Edition `NCName` grammar.
#[inline]
#[must_use]
pub fn is_ncname(value: &str) -> bool {
    litchi_core::xml::is_ncname(value)
}

/// Return whether value follows the XML 1.0 Fifth Edition Name grammar.
#[inline]
#[must_use]
pub fn is_xml_name(value: &str) -> bool {
    litchi_core::xml::is_xml_name(value)
}

/// Return whether value follows the XML Schema `QName` lexical grammar.
#[must_use]
pub fn is_qualified_name(value: &str) -> bool {
    let mut components = value.split(':');
    let first = components.next().unwrap_or_default();
    let second = components.next();
    components.next().is_none() && is_ncname(first) && second.is_none_or(is_ncname)
}
