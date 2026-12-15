//! OpenDocument Spreadsheet output from the authoring workbook.
mod formula;
pub(super) mod source;
pub(super) mod strict;
mod write;

pub(super) use write::{write, write_with_page};
