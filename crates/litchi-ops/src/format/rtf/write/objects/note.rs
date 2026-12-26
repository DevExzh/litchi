//! New footnotes and endnotes.

use super::super::story;
use super::{Code, NewNode, Result, Rtf, refuse};
use litchi_rtf::edit::{InlineObject, RunTables};

/// The note that `node` describes.
pub(super) fn create(
    file: &Rtf,
    node: &NewNode<'_>,
    footnote: bool,
    tables: &mut RunTables,
) -> Result<InlineObject> {
    let (rest, ..) = story::split(node.props(), 2, true)?;
    let text = story::text(file, &rest, tables)?;
    if text.text.is_empty() {
        let message = "a new note needs its text";
        return Err(refuse(Code::MissingProperty, "text", message.into()));
    }
    Ok(text.note(file.package(), footnote)?)
}
