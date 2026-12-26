//! The text of new headers and footers.

use super::{Error, InlineObject};
use crate::edit::{RunFormatPatch, destination_splice, encoded_run_format_controls};
use crate::{Alignment, Package};

/// The text of a new header or footer.
#[derive(Debug, Default)]
pub struct StoryText<'a> {
    /// The text. A line feed ends a paragraph.
    pub text: &'a str,
    /// The character formatting of the text and the field.
    pub format: RunFormatPatch,
    /// The alignment of the paragraph.
    pub alignment: Option<Alignment>,
    /// The direction of the paragraph.
    pub right_to_left: Option<bool>,
    /// A field behind the text.
    pub field: Option<InlineObject>,
}

impl StoryText<'_> {
    /// The content of a header or footer.
    ///
    /// # Errors
    /// Refuses text that RTF cannot hold.
    pub fn header(&self, package: &Package) -> Result<Vec<u8>, Error> {
        let direction = match self.right_to_left {
            Some(true) => r"\rtlpar",
            Some(false) => r"\ltrpar",
            None => "",
        };
        let align = match self.alignment {
            Some(Alignment::Center) => r"\qc",
            Some(Alignment::Right) => r"\qr",
            Some(Alignment::Justify) => r"\qj",
            Some(_) => r"\ql",
            None => "",
        };
        let start = [r"\pard\plain", direction, align, r"\uc1{"];
        let mut bytes = start.concat().into_bytes();
        bytes.extend(encoded_run_format_controls(self.format, package.limits())?);
        if bytes.last().is_some_and(u8::is_ascii_alphanumeric) {
            bytes.push(b' ');
        }
        destination_splice::encode_text(self.text, true, &mut bytes)?;
        bytes.extend(self.field.iter().flat_map(|field| &field.bytes));
        bytes.extend_from_slice(br"}\par");
        Ok(bytes)
    }
}
