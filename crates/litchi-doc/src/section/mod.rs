//! Public semantic section-layout model for Word 97+ documents.
//!
//! The section facade keeps the typed model separate from the focused page
//! border and column owners. Binary SEPX parsing and writing remains in the
//! document package and writer layers, while callers continue to use
//! `crate::section` paths.

pub mod borders;
pub mod columns;

pub(crate) mod dop;
pub use dop::LayoutField;
mod model;

pub use model::{
    Behavior, BreakKind, ChapterNumberSeparator, FootnotePosition, LineNumberRestart,
    LineNumbering, Margins, NoteNumberRestart, NoteSettings, OutlineNumbering, PageGrid,
    PageGridMode, PageLayout, PageNumbering, PageOrientation, PaperSettings, Protection, Section,
    TextFlow, VerticalJustification, VerticalMargin,
};
