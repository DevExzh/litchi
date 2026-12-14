//! OpenDocument Spreadsheet output from the authoring workbook.
mod formula;
pub(super) mod source;
mod strict;
mod write;

pub(super) use write::write;
