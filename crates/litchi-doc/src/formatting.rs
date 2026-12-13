//! Direct character and paragraph formatting on the primary DOC edit.
//!
//! These assignments are staged together against one immutable source. The
//! resulting primary edit can stage further changes and publishes an exact,
//! reversible package patch. Direct property-table changes are retained as
//! auxiliary changes and are refused by semantic-only patch replay.

mod language;
mod proofing;
pub(crate) mod resolution;
mod toggles;
mod transfer;
pub(crate) mod underline;
pub(crate) mod verification;
pub use language::{language_id, language_tag};
pub use resolution::{FormatChecks, RunFormatting, RunValues};
pub use verification::{CharacterSetting, FormattingRange};

use litchi_core::Position;

use crate::body_text::TextTarget;
use crate::parts::chp::{HighlightColor, UnderlineStyle};
use crate::{Edit, EditOptions, Package};

/// A property of the selected character range.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum RunValue {
    /// Highlight colour, including the explicit no-highlight value.
    Highlight(HighlightColor),
    /// Underline pattern.
    Underline(UnderlineStyle),
    /// Character spacing in signed twips.
    Spacing(i16),
    /// Latin-script proofing language as a Windows language identifier.
    LatinLanguage(u16),
    /// East Asian proofing language as a Windows language identifier.
    EastAsianLanguage(u16),
    /// Complex-script proofing language as a Windows language identifier.
    ComplexScriptLanguage(u16),
    /// Hidden character formatting.
    Hidden(bool),
    /// Double strikethrough.
    DoubleStrike(bool),
}

/// A formatting assignment resolved against the source body.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum Assignment {
    /// Set a source range's direct character formatting.
    Run(TextTarget, RunValue),
    /// Replace a style-relative toggle with a literal value. An exact
    /// byte patch retains the previous operand for undo.
    Toggle(TextTarget, crate::body_text::CharacterProperty, bool),
    /// Set automatic character color with a direct, reversible operand.
    AutomaticColor(TextTarget),
    /// Select a character style before applying direct character formatting.
    CharacterStyle(TextTarget, u16),
    /// Apply a native paragraph style before other direct formatting.
    ParagraphStyle(Position, u16),
    /// Set an ordinary body paragraph's zero-based outline level. Nine
    /// means body text. Built-in Heading styles determine their own level.
    OutlineLevel(Position, u8),
    /// Set the supplied default border sides on each row of a top-level
    /// body table. Unspecified sides and direct cell borders are preserved.
    TableBorders(Position, crate::writer::tap::TableBorders),
}

/// Source-specific PAPX replacement prepared before rebuilding the row FKPs.
pub(crate) struct RowEdit {
    pub(crate) mark: u32,
    pub(crate) papx: Vec<u8>,
    /// Offset of the Data pointer inside `papx` and the new PrcData body.
    pub(crate) indirect: Option<(usize, Vec<u8>)>,
}

impl Package {
    /// Start a primary edit with the specified direct formatting already
    /// staged. Limits and edit protection are intersected with the retained
    /// source policy. An error discards all assignments in this call.
    pub fn edit_with_formatting(
        &self,
        options: EditOptions,
        assignments: &[Assignment],
    ) -> crate::package::edit::Result<Edit<'static>> {
        // Use the ordinary opener for version/encryption admission, including
        // an empty assignment list, which stays lazy.
        let edit = self.edit_with_options(options.clone())?;
        if assignments.is_empty() {
            return Ok(edit);
        }
        let options = self.constrained_edit_options(options);
        let mut body = self.body_snapshot(&options)?.edit()?;
        for &assignment in assignments {
            body.set_formatting(self, assignment)?;
        }
        body.verify_formatting(self, assignments)?;
        Ok(Edit::from_body(
            self.clone().with_edit_options(&options),
            body,
        ))
    }
}
