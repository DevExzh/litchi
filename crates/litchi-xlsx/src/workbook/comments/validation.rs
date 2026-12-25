//! Semantic safety checks for classic worksheet comments.

use super::model::Comments;
use super::{MAX_TEXT_BYTES, codec};
use crate::error::{Result, invalid};

/// Validate the complete typed graph through the existing comments codec.
pub(crate) fn comments(value: &Comments) -> Result<()> {
    codec::validate_comments(value)
}

/// Validate author/comment text before it enters a staged graph.
pub(crate) fn text(value: &str, field: &str) -> Result<()> {
    if value.len() > MAX_TEXT_BYTES {
        return Err(invalid(format!(
            "classic comments {field} exceeds the configured text bound"
        )));
    }
    if !litchi_core::xml::is_xml_text(value) {
        return Err(invalid(format!(
            "classic comments {field} contains a character forbidden by XML 1.0"
        )));
    }
    Ok(())
}
