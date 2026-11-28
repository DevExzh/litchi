//! Family views of a [`File`](crate::File): borrowed, format-neutral reads
//! for one family of formats.
//!
//! `File::document`,
//! `File::presentation` and
//! `File::workbook` return them, refusing a file of
//! another family with [`Code::UnsupportedFormat`](crate::Code::UnsupportedFormat).
//! The views carry the reads the facade's `Document`, `Presentation` and
//! `sheet::Workbook` types offered, with the same per-format behavior; the
//! element values they return are the [`crate::compat`] wrappers, which the
//! node view replaces.

#[cfg(document_view)]
pub(crate) mod document;
pub(crate) mod mode;
#[cfg(presentation_view)]
pub(crate) mod presentation;
#[cfg(workbook_view)]
pub mod sheet;
#[cfg(workbook_view)]
mod workbook;

#[cfg(document_view)]
pub use document::DocumentView;
#[cfg(presentation_view)]
pub use presentation::PresentationView;
#[cfg(workbook_view)]
pub use workbook::WorkbookView;

/// Unified document rendering mode.
pub use mode::Mode;

mod json;
pub use json::Json;
