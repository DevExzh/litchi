//! Semantic layers for the paragraph codec.

mod addressable;
pub use addressable::RunLocation;
mod content;
mod editing;
mod inlines;
mod paragraph_properties;
mod run;
mod run_contents;
mod run_properties;
mod runs;
mod symbol;
mod text;
mod xml;

pub use content::TextPiece;
pub(super) use inlines::parse_inlines;
pub(crate) use paragraph_properties::DirectNumbering;
pub(crate) use symbol::{Removed, run_symbol};
pub(crate) use text::{
    extract_word_paragraph_text, extract_word_paragraph_text_with_bindings, extract_word_text,
    extract_word_text_with_bindings, for_each_word_text_chunk, semantic_text_raw_xml_limit,
    write_text_to, write_text_to_with_operation_check,
};
pub(crate) use xml::is_fragment_word_name;
