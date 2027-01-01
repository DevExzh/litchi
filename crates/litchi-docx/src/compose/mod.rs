//! A typed, whole-document model of a WordprocessingML document, with a
//! reader that lowers a [`Package`](crate::Package) into it and a writer
//! that builds a new package from it.
//!
//! The model covers what a word-processing document carries independently of
//! its file format: styles with inheritance, numbering definitions and
//! instances, sections with their header and footer sets, paragraphs and
//! runs with typed properties, tables (nested ones included), fields,
//! bookmarks, footnotes, endnotes, comments with their ranges, tracked
//! insertions and deletions, and inline and floating pictures. Lengths keep
//! the integer units WordprocessingML stores: twips for indents, spacing and
//! page geometry, half-points for font sizes, eighths of a point for border
//! widths and EMUs for drawing extents.
//!
//! [`read()`] and [`write()`] never lose content silently: each construct they
//! cannot carry is listed as a [`Notice`].
//!
//! ```
//! use litchi_docx::compose::{self, Block, Document, Inline, Paragraph};
//!
//! let mut document = Document::default();
//! document.body.push(Block::Paragraph(Paragraph {
//!     inlines: vec![Inline::Text {
//!         text: "Hello".to_owned(),
//!         props: Default::default(),
//!     }],
//!     ..Paragraph::default()
//! }));
//! let written = compose::write(&document)?;
//! let (read, _) = compose::read(&written.package)?;
//! assert_eq!(read.body.len(), 1);
//! # Ok::<(), litchi_docx::Error>(())
//! ```

use litchi_core::language as lang;
mod model;
mod notice;
pub(crate) mod read;
mod table;
mod vocab;
mod watermark;
mod write;

#[cfg(test)]
mod tests;

pub use lang::{language_id, language_tag};
pub use model::*;
pub use notice::{Aspect, Cause, Notice, Place, Severity, StoryKind};
pub use read::{read, read_extended};
#[cfg(feature = "equation")]
pub use read::{read_for_verification, read_with_limits, read_with_resources};
pub use write::{
    MAX_PART_ATTRIBUTES, Options, Written, write, write_with_options, write_with_resources,
};

use litchi_core::RGBColor;

/// `RRGGBB`, upper case.
fn rgb_hex(color: RGBColor) -> String {
    format!("{:02X}{:02X}{:02X}", color.r, color.g, color.b)
}

/// Parses `RRGGBB` (or `AARRGGBB`, ignoring alpha).
fn parse_hex(hex: &str) -> Option<RGBColor> {
    let rgb = match hex.len() {
        6 => hex,
        8 => hex.get(2..)?,
        _ => return None,
    };
    let value = u32::from_str_radix(rgb, 16).ok()?;
    let [blue, green, red, _] = value.to_le_bytes();
    Some(RGBColor::new(red, green, blue))
}
