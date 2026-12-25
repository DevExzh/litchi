#![expect(
    clippy::module_name_repetitions,
    reason = "public names retain established OOXML facade terminology"
)]
//! Layered `WordprocessingML` paragraph and run models.
//!
//! The semantic XML-backed values live in `model`, streaming `WordprocessingML`
//! parsing lives in `codec`, and relationship-backed hyperlink resolution
//! lives in `package`. This module remains the historical `crate::paragraph`
//! facade.

mod codec;
pub mod collapsed;
pub mod extensions;
mod kind;
mod model;
mod package;

#[cfg(test)]
mod tests;

pub use crate::run_effects;
pub use crate::run_effects::Effects;
pub use crate::run_symbols::{Symbol, Symbols};
pub use codec::TextPiece;
pub use collapsed::{Collapsed, Snapshot};
pub use extensions::{Extensions, Id, Ids};
pub use kind::InlineKind;
pub use model::{
    Inline, InlineHyperlink, LineSpacingRule, OpaqueInline, OpaqueRunContent, Paragraph,
    ParagraphSpacing, Run, RunBreak, RunBreakClear, RunBreakType, RunContent, RunProperties,
    RunUnderline, RunUnderlineColor,
};

pub(crate) use codec::{
    DirectNumbering, Removed, extract_word_paragraph_text,
    extract_word_paragraph_text_with_bindings, extract_word_text, extract_word_text_with_bindings,
    for_each_word_text_chunk, is_fragment_word_name, run_symbol, semantic_text_raw_xml_limit,
    write_text_to, write_text_to_with_operation_check,
};

pub use codec::RunLocation;
