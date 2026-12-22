//! Convert workbooks, documents and presentations to Markdown.
//!
//! [`ToMarkdown`](crate::markdown::ToMarkdown) is implemented for
//! [`File`](crate::File), its workbook, document and presentation views, and
//! the element wrappers those views return. A document converts paragraph by
//! paragraph and table by table, with direct formatting, lists, headings,
//! DOCX hyperlinks, images and notes. Pages places tables and text boxes at
//! their body anchors. A presentation converts to one `# Slide N` section per slide.
//! PPTX and Keynote include slide tables between the surrounding text
//! blocks. Keynote omits speaker notes. DOC, DOCX, RTF and ODT omit review
//! comments and their reference marks. The selected body text is included.
//! Unsupported content can return a typed [`Error`](crate::Error). Excel,
//! ODS and Numbers workbooks use one section per worksheet.
//!
//! ```
//! # #[cfg(feature = "docx")]
//! # {
//! use litchi::markdown::{MarkdownOptions, TableStyle, ToMarkdown};
//!
//! let path = concat!(
//!     env!("CARGO_MANIFEST_DIR"),
//!     "/../../test-data/ooxml/docx/documentProperties.docx"
//! );
//! let file = litchi::open(path)?;
//! assert_eq!(file.to_markdown()?, "Hello World\\!\n\n");
//!
//! let options = MarkdownOptions::new()
//!     .with_styles(false)
//!     .with_table_style(TableStyle::MinimalHtml);
//! assert_eq!(file.to_markdown_with_options(&options)?, "Hello World\\!\n\n");
//! # }
//! # Ok::<(), litchi::Error>(())
//! ```
//!
//! The conversion lives in `litchi-ops`, next to [`File`](crate::File),
//! because the trait and `File` are both foreign to this crate.

// Re-export public API (format-agnostic helpers live in litchi-markdown)
pub use litchi_markdown::{
    EquationStyle, LineBreakStyle, MarkdownOptions, ScriptStyle, StrikethroughStyle, TableStyle,
    ToMarkdown, unicode,
};

#[cfg(litchi_unified)]
pub use litchi_ops::markdown::{ImageConverter, MarkdownExport, MarkdownOutput};
