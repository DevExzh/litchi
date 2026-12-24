//! Structural and resource validation for table-template semantics.

use litchi_core::{Error, Result};

use super::semantic::{Region, Template};

pub(super) const MAX_TEMPLATES: usize = 1_000_000;
pub(super) const MAX_VALUE_BYTES: usize = 65_536;
pub(super) const MAX_AGGREGATE_BYTES: usize = 16 * 1_048_576;
pub(super) const MAX_EXTENSION_DEPTH: usize = 256;
pub(super) const MAX_XML_DEPTH: usize = 1_024;

/// Validate a template's required band structure and style references.
impl Template {
    ///
    /// # Errors
    /// Returns an error when the operation cannot be completed.
    pub fn validate(&self) -> Result<()> {
        validate_template_value(&self.name, "table template name")?;
        if self.first_row_start_column.is_none()
            || self.first_row_end_column.is_none()
            || self.last_row_start_column.is_none()
            || self.last_row_end_column.is_none()
        {
            return Err(Error::InvalidFormat(
                "table template requires all four row edge selectors".to_string(),
            ));
        }
        if self.body.is_none() {
            return Err(Error::InvalidFormat(
                "table template requires a body style".to_string(),
            ));
        }
        for region in Region::ALL {
            let Some(style) = self.region(region) else {
                continue;
            };
            validate_style_name_ref(style.style_name.as_str(), "table template style name")?;
            if let Some(paragraph) = &style.paragraph_style_name {
                if region == Region::Background {
                    return Err(Error::InvalidFormat(
                        "table:background cannot have a paragraph style".to_string(),
                    ));
                }
                validate_style_name_ref(paragraph, "table template paragraph style name")?;
            }
        }
        Ok(())
    }
}

pub(super) fn validate_template_value(value: &str, name: &str) -> Result<()> {
    if value.len() > MAX_VALUE_BYTES {
        return Err(Error::InvalidFormat(format!("{name} exceeds 64 KiB")));
    }
    if value
        .bytes()
        .any(|byte| byte < 0x20 && !matches!(byte, 0x09 | 0x0A | 0x0D))
    {
        return Err(Error::InvalidFormat(format!(
            "{name} contains an XML-forbidden control character"
        )));
    }
    Ok(())
}

/// Validate the ODF `styleNameRef` datatype: either the empty string or an
/// XML `NCName`.  The schema deliberately permits an empty style reference,
/// while a non-empty reference must reject spaces, colons, and other names
/// outside the XML name character classes.
pub(super) fn validate_style_name_ref(value: &str, name: &str) -> Result<()> {
    validate_template_value(value, name)?;
    if value.is_empty() {
        return Ok(());
    }
    if !litchi_core::xml::is_ncname(value) {
        return Err(Error::InvalidFormat(format!(
            "{name} must be an XML NCName or empty"
        )));
    }
    Ok(())
}
