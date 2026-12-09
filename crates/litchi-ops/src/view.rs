//! Family views of a [`File`](crate::File): borrowed, format-neutral reads
//! for one family of formats.
//!
//! `File::document`,
//! `File::presentation` and
//! `File::workbook` return them, refusing a file of
//! another family with [`Code::UnsupportedFormat`](crate::Code::UnsupportedFormat).
//! Every format [`Family::of`](crate::Family::of) places in a family is
//! served by that family's view.
//!
//! The views are the typed, family-level model of a file: `document`
//! returns paragraphs, runs and tables, `presentation` returns slides, and
//! the workbook view lends worksheets and cells through the generic
//! [`litchi_core::sheet`] traits (`sheet`). Each element keeps its
//! format's own value, so format-specific detail stays one match away. The
//! node view (`File::get`, `File::query`) is the element-level model that
//! addresses and edits individual nodes by path.

#[cfg(document_view)]
pub mod document;
pub(crate) mod mode;
#[cfg(presentation_view)]
pub mod presentation;
#[cfg(workbook_view)]
pub mod sheet;
#[cfg(workbook_view)]
pub(crate) mod workbook;

#[cfg(document_view)]
pub use document::{DocumentView, ParagraphIter, TableIter};
#[cfg(presentation_view)]
pub use presentation::{PresentationView, SlideIter};
#[cfg(workbook_view)]
pub use workbook::WorkbookView;

/// Unified document rendering mode and the bounds of a rendered view.
pub use mode::{Column, Mode, Options, OptionsBuilder, SheetRange};

pub(crate) mod issues;
mod json;
pub use json::Json;
