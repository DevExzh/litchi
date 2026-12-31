//! Layered `SpreadsheetDrawing` ownership.
//!
//! `model` owns the contextual object inventory and `codec` owns the
//! namespace-aware, bounded XML reader. Shape authoring and full `DrawingML`
//! text parsing remain in their existing `shapes` owner; the text facade here
//! reuses [`litchi_drawingml`] without copying its vocabulary.

mod codec;
pub mod edit;
pub(crate) mod empty;
pub mod math;
mod model;
pub mod source;
mod svg;
pub mod worksheet_source;

pub use codec::parse;
pub use model::{Chart, ContentPartSelector, Drawing, Object, Picture, Unknown, UnknownKind, text};
pub use source::{
    ByteRange, ContentPartProfile, ContentPartSource, DrawingDialect, ElementRange, PictureSource,
    RelationshipDialect, RelationshipReference, ScanLimits, SourceDrawing, SvgOwner, SvgOwnerState,
};
pub use svg::{PictureSelector, SvgInput};
pub use worksheet_source::{
    WorksheetDrawingReference, WorksheetSourceLimits, WorksheetSourceScan,
    scan_worksheet_drawing_references,
};

/// Complete `SpreadsheetDrawing` anchor geometry.
pub use litchi_spreadsheet_drawing::shape::{
    Anchor as DrawingAnchor, CellMarker, EditAs, Emu, EmuExtent, EmuOffset,
};

pub use litchi_spreadsheet_drawing::DrawingLinks;

#[cfg(test)]
mod source_tests;
#[cfg(test)]
mod tests;
