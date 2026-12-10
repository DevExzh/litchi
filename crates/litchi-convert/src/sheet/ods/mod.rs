//! OpenDocument Spreadsheet output from the authoring workbook.
mod formula;
pub(super) mod read;
pub(super) mod source;
mod write;

pub(super) use write::write;
