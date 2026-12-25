//! Typed authoring of a new SpreadsheetML workbook.

mod columns;
pub mod drawing;
pub mod formula;
/// DrawingML chart model and codec for authored spreadsheet charts.
pub use litchi_drawingml::chart;
use litchi_sheet::number_format::wire as numfmt;
pub mod model;
mod objects;
mod opc;
mod pivots;
mod visual;
mod write;

pub use litchi_spreadsheet_drawing::vml::{NoteBox, NoteBoxes, note_boxes};
pub use model::*;
pub use objects::{ObjectParts, VisualRule};
pub use pivots::PivotParts;
pub use write::{Options, write, write_to, write_to_with_parts, write_to_with_pivots};
