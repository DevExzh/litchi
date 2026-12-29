//! Unified operations layer for Litchi.
//!
//! This crate is the home of the format-agnostic operations surface: one way to open,
//! read, query, and edit any document Litchi understands, dispatched statically to
//! the existing per-format owners and their snapshot/Edit/Commit/Patch
//! transactions. It is a dispatch-and-coercion layer, not a second document
//! model. The `litchi` facade re-exports its entry points, so users see a
//! single `litchi::open()`.
//!
//! # Opening and reading
//!
//! `open` and `open_bytes` detect the format from the content in one
//! pass and return a [`File`]: a flat enum with one variant per format, plus
//! [`File::Locked`] for encrypted and [`File::Signed`] for signed inputs.
//! [`OpenOptions`] carries limits and policy; the common case needs none.
//!
//! ```no_run
//! use litchi_ops::File;
//!
//! # #[cfg(feature = "xlsx")]
//! # fn main() -> litchi_ops::Result<()> {
//! let file = litchi_ops::open("quarterly.xlsx")?;
//! println!("{:?}: {}", file.format(), file.text()?);
//! if let File::Xlsx(xlsx) = &file {
//!     // Format-specific reads live on the handle.
//!     let data = xlsx.sheet("dAtA")?;
//!     # let _ = data;
//! }
//! println!("{:?}", file.workbook()?.worksheet_names()?);
//! # Ok(())
//! # }
//! # #[cfg(not(feature = "xlsx"))]
//! # fn main() {}
//! ```
//!
//! Every failure is one typed [`Error`] with a stable [`Code`].
//!
//! # Markdown
//!
//! With the `markdown` feature, [`File`], its workbook, document and presentation
//! views and the document elements of `view::document` implement
//! `litchi_markdown::ToMarkdown`, reporting this crate's typed [`Error`].
//!
//! ```no_run
//! # #[cfg(all(feature = "markdown", feature = "docx"))]
//! # {
//! use litchi_markdown::{MarkdownOptions, ToMarkdown};
//!
//! let file = litchi_ops::open("report.docx")?;
//! println!("{}", file.to_markdown()?);
//! let plain = MarkdownOptions::new().with_styles(false);
//! println!("{}", file.to_markdown_with_options(&plain)?);
//! # }
//! # Ok::<(), litchi_ops::Error>(())
//! ```
//!
//! - Documents (DOC, DOCX, RTF, ODT) convert paragraph by paragraph and
//!   table by table, in document order. DOC and DOCX write hyperlinks as
//!   links, footnotes and endnotes as `[^fn-N]` and `[^en-N]` references
//!   with their definitions after the body, and pictures as `data:` URI
//!   images (an `![alt]` placeholder when the bytes cannot be read or the
//!   export's 64 MiB of image data is spent); RTF writes hyperlinks and
//!   notes the same way, and other fields' results as plain text, a result
//!   spanning lines as new paragraphs. A field
//!   shows its cached result, never its instruction; a field without a
//!   result shows nothing, except the button text of a `MACROBUTTON` or
//!   `GOTOBUTTON` field and the character of a `SYMBOL` field. A page or
//!   column break starts a new paragraph. Pages places tables and text
//!   boxes at their body anchors and includes notes and nonempty header
//!   and footer slots.
//! - DOCX paragraphs styled as `Code`, `CodeBlock` or `Preformatted` use
//!   fenced code blocks. A list item keeps its marker and uses inline
//!   code with `<br>` between lines. Both forms keep visible text, including
//!   link labels, and omit link destinations and inline formatting.
//!   In prose, whitespace at the edges of bold, italic and strikethrough
//!   spans goes outside the Markdown delimiters.
//! - Presentations (PPT, PPTX, ODP, Keynote) convert to one `# Slide N`
//!   section per slide, separated by thematic breaks. PPTX and Keynote
//!   keep tables between the surrounding text blocks. Keynote includes
//!   text boxes and omits speaker notes. Keynote and Pages omit tables
//!   with shared list segments or more than eight list segment references.
//! - Excel, OpenDocument and Numbers workbooks produce a section per
//!   worksheet. Numbers gives each table its own worksheet. The first
//!   row of the trimmed range is the header. Hidden tabs carry `(hidden)`,
//!   and merged ranges use HTML row and column spans. Excel cells use en-US
//!   number formats and stored formula results. ODS cells use their stored
//!   display text. iWork tables show saved formula results or the expression
//!   when no result is available. Charts and images appear as placeholders.
//!   Each table is limited to four million cells and each export to
//!   64 MiB of UTF-8.
//! - A [`File::Locked`] is refused with [`Code::DocumentProtected`]; a
//!   [`File::Signed`] converts the file it wraps.
//!
//! The conversion refuses what Markdown cannot carry instead of dropping it:
//!
//! | Condition | Code |
//! |---|---|
//! | Content Markdown cannot represent faithfully: unresolved list numbering, active `altChunk` blocks, text boxes and content controls inside a DOCX paragraph, hyperlinks, notes or images it cannot place (an RTF note in a table cell, an RTF hyperlink whose text spans lines, an ODT hyperlink, note or image), `EQ` fields without a cached result, equations without a LaTeX form | [`Code::UnsupportedElement`] |
//! | Output that needs a cargo feature this build lacks (`equation` for equations, `yaml` for front matter) | [`Code::UnsupportedCapability`], with a suggestion |
//! | Malformed content met while converting, such as a note the body references but the package lacks | [`Code::CorruptFile`] |
//! | A failed internal invariant of the conversion | [`Code::InternalError`] |
//! | A source-backed file that changed during or after the conversion | [`Code::IoError`] |
//!
//! Read failures keep the leaf's typed error as [`Error::leaf`], and every
//! error a document or presentation conversion reports names the format.
//!
//! # Status
//!
//! Every format reads and writes through [`File`]: paths, queries and views;
//! [`File::set`], [`File::add`], [`File::remove`], [`File::move_to`] and
//! [`File::swap`], each returning a new [`File`]; [`File::edit`] transactions
//! with exact inverse patches; [`batch`] payloads of [`BatchItem`]s; and
//! publication through [`File::save`], [`File::save_as`], [`File::to_bytes`]
//! and [`File::write_to`]. [`create`] starts a new file. Coverage differs per
//! element and format; [`File::capabilities`] reports the supported verbs and
//! properties and the typed gaps of each handle. The family views of
//! [`view`] read a whole document, presentation or workbook as typed
//! paragraphs, tables, slides and worksheets.
#![cfg_attr(docsrs, feature(doc_cfg))]
#![forbid(unsafe_code)]

pub mod batch;
#[cfg(all(
    feature = "eval",
    any(feature = "xlsx", feature = "xlsb", feature = "xls")
))]
pub mod calc;
pub mod capabilities;
#[cfg(feature = "conversion")]
pub mod conversion;
mod create;
pub mod error;
#[cfg(any(
    feature = "doc",
    feature = "docx",
    feature = "ppt",
    feature = "pptx",
    feature = "xls",
    feature = "xlsx",
    feature = "xlsb",
    feature = "rtf",
    feature = "odt",
    feature = "ods",
    feature = "odp"
))]
mod extract;
#[path = "extract/report.rs"]
pub mod extraction;
mod file;
mod find;
pub mod format;
pub mod import;
mod locked;
#[cfg(feature = "markdown")]
pub mod markdown;
pub mod merge;
pub mod new_node;
pub mod node;
#[cfg(any(
    feature = "doc",
    feature = "docx",
    feature = "ppt",
    feature = "pptx",
    feature = "xls",
    feature = "xlsx",
    feature = "xlsb",
    feature = "rtf",
    feature = "odt",
    feature = "ods",
    feature = "odp",
    feature = "pages",
    feature = "keynote",
    feature = "numbers",
    odf_objects
))]
mod open;
mod options;
pub mod path;
pub mod placement;
pub mod props;
pub mod query;
pub mod raw;
mod read;
pub mod refresh;
mod registry;
mod save;
pub mod schema;
mod signed;
pub mod target;
mod tolerance;
pub mod transaction;
pub mod value;
pub mod view;
pub mod vocab;
mod write;

#[cfg(test)]
mod tests;

pub use batch::{Applied, BatchCommit, BatchItem, BatchMode, ItemResult};
pub use create::{Conformance, CreateOptions, Flavor, create, create_with};
pub use error::{Code, Error, Result};
pub use file::{Family, File};
pub use locked::{EncryptionKind, Locked};
pub use new_node::{Added, IntoNode, NewNode};
#[cfg(any(
    feature = "doc",
    feature = "docx",
    feature = "ppt",
    feature = "pptx",
    feature = "xls",
    feature = "xlsx",
    feature = "xlsb",
    feature = "rtf",
    feature = "odt",
    feature = "ods",
    feature = "odp",
    feature = "pages",
    feature = "keynote",
    feature = "numbers",
    odf_objects
))]
pub use open::{
    open, open_bytes, open_bytes_with, open_bytes_with_tail, open_with, open_with_tail,
};
#[cfg(all(
    any(feature = "docx", feature = "pptx", feature = "xlsx", feature = "xlsb"),
    any(unix, windows)
))]
pub use open::{open_prepared, open_prepared_with};
#[cfg(feature = "doc")]
pub use options::DocOptions;
pub use options::{OpenOptions, SourceMode};
pub use placement::{IntoPlacement, Placement};
pub use props::{Assign, IntoProps, Key, PropValue, Props};
pub use save::{Overwrite, SaveOptions, SaveTo, Saved};
pub use schema::schema;
pub use signed::{SignatureOrigin, Signed};
pub use target::{IntoTarget, TargetArg};
pub use tolerance::ToleranceReport;
pub use transaction::EditOptions;
#[cfg(document_view)]
pub use view::DocumentView;
#[cfg(presentation_view)]
pub use view::PresentationView;
#[cfg(workbook_view)]
pub use view::WorkbookView;
pub use vocab::{ElementKind, PropKey, keys, tokens};

/// The password `Locked::unlock` consumes to open a [`Locked`] file: owned,
/// never `Clone`, redacted in `Debug`, and zeroized on drop.
///
/// ```
/// let password = litchi_ops::Password::new("pa55word".to_owned());
/// assert_eq!(format!("{password:?}"), "Password([REDACTED])");
/// ```
#[cfg(feature = "encryption")]
pub use litchi_crypto::ooxml::Password;

/// The bounds on the external-link records (linked workbooks, their sheet
/// names and cached cell values) a legacy Excel (`.xls`) reader keeps, set
/// with [`OpenOptions::xls_external_link_limits`].
#[cfg(feature = "xls")]
pub use litchi_xls::ExternalLinkLimits;

/// Which bound of [`ExternalLinkLimits`] an open exceeded, as
/// [`error::LimitOption::XlsExternalLink`] names it.
#[cfg(feature = "xls")]
pub use litchi_xls::ExternalLinkLimitKind;

/// Format detection: classify a path, reader, or byte buffer, optionally
/// retaining the parsed owner or the prepared OOXML package.
#[cfg(any(
    feature = "doc",
    feature = "docx",
    feature = "ppt",
    feature = "pptx",
    feature = "xls",
    feature = "xlsx",
    feature = "xlsb",
    feature = "rtf",
    feature = "odt",
    feature = "ods",
    feature = "odp",
    feature = "pages",
    feature = "keynote",
    feature = "numbers",
    odf_objects
))]
pub mod detect;

// `detect` moved verbatim from the facade, which names its OPC and PPTX leaf
// owners through the re-export modules `crate::opc` and `crate::pptx`. These
// private aliases keep those paths.
#[cfg(feature = "opc")]
#[allow(
    unused_imports,
    reason = "an `opc` build without an OPC-consuming format names no `crate::opc` path"
)]
use litchi_opc as opc;
#[cfg(feature = "pptx")]
use litchi_pptx as pptx;

pub use path::{IntoPath, PathArg};
pub use query::{IntoQuery, QueryArg};
