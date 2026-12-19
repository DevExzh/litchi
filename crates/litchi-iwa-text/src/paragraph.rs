//! Dependency-free paragraph formatting vocabulary shared by iWork formats.

pub mod border;
pub mod direction;
pub mod drop_cap;
pub mod flow;
pub mod format;
pub mod list;
pub mod style;
pub mod tabs;

pub use direction::WritingDirection;
pub use flow::{Flow, Hyphenation};
pub use format::{
    Border, Borders, Format, IndentPoints, Indents, LineSpacing, LineSpacingMultiple,
    LineSpacingPoints, Spacing, SpacingPoints,
};
pub use tabs::{Alignment, DecimalCharacter, DefaultInterval, Leader, Position, Stop, Stops};

/// Whether a character ends a paragraph in native iWork text storage.
///
/// Each separator occupies one UTF-16 unit. CR followed by LF leaves
/// an empty paragraph between the two boundaries. U+2028 starts a new
/// line inside the current paragraph.
#[must_use]
pub const fn is_break(character: char) -> bool {
    matches!(character, '\n' | '\r' | '\u{b}' | '\u{c}' | '\u{2029}')
}
