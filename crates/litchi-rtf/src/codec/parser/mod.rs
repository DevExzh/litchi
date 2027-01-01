//! RTF parser owner.
//!
//! Token-to-document assembly lives in [`codec`], while focused parser
//! regression coverage lives in [`tests`].

mod codec;

#[cfg(test)]
mod tests;

pub(crate) use codec::RtfEncoding as SourceTextEncoding;
pub(crate) use codec::{
    MAX_GROUP_NESTING_DEPTH, MAX_OBJECT_DATA_BYTES, MAX_OBJECTS, MAX_PICTURE_DATA_BYTES,
    MAX_TEXT_INTERMEDIATE_BYTES, ParsedDocument, Parser, check_group_depth, control_symbol_text,
    group_end, unicode_text_group,
};

// Destination stories charge four bytes for each buffered UTF-16 unit.
pub(crate) const STORY_UNITS: usize = MAX_TEXT_INTERMEDIATE_BYTES / 4;
