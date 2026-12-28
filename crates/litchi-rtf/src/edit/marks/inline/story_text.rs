//! The text of new headers and notes. A note is written as Word writes it:
//! the mark, the note behind it, and the same mark in front of its text.

use super::{Error, Expected, InlineObject};
use crate::edit::RunTables;
use crate::edit::{RunFormatPatch, destination_splice, encoded_run_format_controls};
use crate::{Alignment, Package};

/// The text of a new header, footer or note.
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
    /// Write the paragraph. `mark` precedes the text.
    fn write(&self, package: &Package, style: &str, mark: &str) -> Result<Vec<u8>, Error> {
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
        let start = [r"\pard\plain", style, direction, align, r"\uc1", mark, "{"];
        let mut bytes = start.concat().into_bytes();
        bytes.extend(encoded_run_format_controls(self.format, package.limits())?);
        if bytes.last().is_some_and(u8::is_ascii_alphanumeric) {
            bytes.push(b' ');
        }
        destination_splice::encode_text(self.text, true, &mut bytes)?;
        bytes.extend(self.field.iter().flat_map(|field| &field.bytes));
        bytes.push(b'}');
        Ok(bytes)
    }

    /// The content of a header or footer.
    ///
    /// # Errors
    /// Refuses text that RTF cannot hold.
    pub fn header(&self, package: &Package) -> Result<Vec<u8>, Error> {
        let mut bytes = self.write(package, "", "")?;
        bytes.extend_from_slice(br"\par");
        Ok(bytes)
    }

    /// A footnote, or an endnote, that Word numbers. Its text has 10 points
    /// if the format does not set a size.
    ///
    /// # Errors
    /// Refuses text that RTF cannot hold.
    pub fn note(&self, tables: &mut RunTables, footnote: bool) -> Result<InlineObject, Error> {
        let (body, reference) = tables.note_styles(footnote)?;
        let kind = if footnote { "" } else { r"\ftnalt" };
        let mark = format!(r"{{\cs{reference}\super\chftn");
        let text = self.write(
            &tables.source,
            &format!(r"\s{body}"),
            &[r"\fs20", &mark, "}"].concat(),
        )?;
        let start = [mark.as_str(), r"{\footnote", kind].concat();
        let bytes = [start.as_bytes(), &text, b"}}"].concat();
        let expected = Expected::Note(footnote, self.text.to_owned());
        Ok(InlineObject::new(bytes, expected))
    }
}
