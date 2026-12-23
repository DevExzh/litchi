//! Layered `SpreadsheetDrawing` ownership.
//!
//! `model` owns the contextual object inventory and `codec` owns the
//! namespace-aware, bounded XML reader. Shape authoring and full `DrawingML`
//! text parsing remain in their existing `shapes` owner; the text facade here
//! reuses [`litchi_drawingml`] without copying its vocabulary.

mod codec;
pub mod edit;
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

/// Media and chart relationships attached to a worksheet drawing. Image
/// relationships can also supply a shape fill or fallback image.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
#[non_exhaustive]
pub struct DrawingLinks {
    /// The sheet has drawing content or a part too large for the empty-root probe.
    pub present: bool,
    /// The drawing refers to an image.
    pub images: bool,
    /// The drawing refers to an ordinary or extended chart.
    pub charts: bool,
}

impl DrawingLinks {
    pub(crate) fn inspect(relationships: &litchi_opc::Relationships) -> Self {
        use litchi_opc::constants::relationship_type as rt;
        let mut links = Self {
            present: true,
            ..Self::default()
        };
        for link in relationships.iter() {
            links.images |= matches!(link.reltype(), rt::IMAGE | rt::STRICT_IMAGE);
            links.charts |= crate::chart::edit::is_chart_relationship(link.reltype());
            if links.images && links.charts {
                break;
            }
        }
        links
    }
}

#[cfg(test)]
mod source_tests;
#[cfg(test)]
mod tests;
