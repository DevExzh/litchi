//! Markdown export for [`File`], its family views and document elements.
//!
//! [`ToMarkdown::to_markdown`] uses the default options. With
//! [`ToMarkdown::to_markdown_with_options`], callers can select
//! [`LineBreakStyle::Hard`] for manual line breaks inside paragraphs.
//! The [crate documentation](crate#markdown) describes the supported
//! projections and their errors.

#[cfg(feature = "doc")]
mod doc;
#[cfg(any(feature = "doc", feature = "docx", feature = "rtf", feature = "odt"))]
mod document;
#[cfg(feature = "docx")]
mod docx;
#[cfg(any(feature = "doc", feature = "docx", feature = "rtf"))]
mod inline;
#[cfg(any(feature = "pages", feature = "keynote"))]
mod iwork;
#[cfg(feature = "odt")]
mod odt_table;
#[cfg(any(feature = "ppt", feature = "pptx", feature = "odp"))]
mod presentation;
#[cfg(feature = "rtf")]
mod rtf;
#[cfg(any(
    feature = "doc",
    feature = "docx",
    feature = "odt",
    feature = "rtf",
    feature = "xls",
    feature = "xlsx",
    feature = "xlsb",
    feature = "ods",
    feature = "numbers",
    feature = "pages"
))]
mod table;
#[cfg(any(workbook_view, feature = "pages"))]
pub(crate) mod workbook;
#[cfg(any(feature = "doc", feature = "docx", feature = "rtf", feature = "odt"))]
mod writer;

#[cfg(test)]
mod tests;

use litchi_core::FileFormat;
pub use litchi_markdown::{LineBreakStyle, MarkdownOptions, ToMarkdown};

#[cfg(document_view)]
use crate::DocumentView;
#[cfg(presentation_view)]
use crate::PresentationView;
use crate::{Code, Error, File, Result};

impl ToMarkdown for File {
    type Error = Error;

    /// Convert a workbook, document or presentation to Markdown (a Pages document or a
    /// Keynote presentation included); a [`File::Signed`] converts the file
    /// it wraps.
    ///
    /// # Errors
    ///
    /// Returns [`Code::UnsupportedCapability`] for formats without Markdown support,
    /// [`Code::DocumentProtected`] for a [`File::Locked`], and otherwise the
    /// errors the [crate documentation](crate#markdown) lists.
    #[cfg_attr(
        not(any(
            feature = "doc",
            feature = "docx",
            feature = "rtf",
            feature = "odt",
            feature = "ppt",
            feature = "pptx",
            feature = "odp",
            feature = "pages",
            feature = "keynote",
            feature = "xls",
            feature = "xlsx",
            feature = "xlsb",
            feature = "ods",
            feature = "numbers"
        )),
        allow(
            clippy::only_used_in_recursion,
            reason = "only a signed file forwards options in a build without a Markdown projection"
        )
    )]
    fn to_markdown_with_options(&self, options: &MarkdownOptions) -> Result<String> {
        match self {
            #[cfg(feature = "docx")]
            Self::Docx(handle) => DocumentView::docx(handle).to_markdown_with_options(options),
            #[cfg(feature = "doc")]
            Self::Doc(handle) => DocumentView::doc(handle).to_markdown_with_options(options),
            #[cfg(feature = "rtf")]
            Self::Rtf(handle) => DocumentView::rtf(handle).to_markdown_with_options(options),
            #[cfg(feature = "odt")]
            Self::Odt(handle) | Self::Oth(handle) | Self::Odm(handle) => {
                DocumentView::odt(handle).to_markdown_with_options(options)
            },
            #[cfg(feature = "pptx")]
            Self::Pptx(handle) => PresentationView::pptx(handle).to_markdown_with_options(options),
            #[cfg(feature = "ppt")]
            Self::Ppt(handle) => PresentationView::ppt(handle).to_markdown_with_options(options),
            #[cfg(feature = "odp")]
            Self::Odp(handle) => PresentationView::odp(handle).to_markdown_with_options(options),
            #[cfg(feature = "pages")]
            Self::Pages(handle) => {
                iwork::convert(handle, options).map_err(|error| in_format(error, FileFormat::Pages))
            },
            #[cfg(feature = "keynote")]
            Self::Keynote(handle) => iwork::convert(handle, options)
                .map_err(|error| in_format(error, FileFormat::Keynote)),
            #[cfg(feature = "xls")]
            Self::Xls(file) => crate::WorkbookView::xls(file).to_markdown_with_options(options),
            #[cfg(feature = "xlsx")]
            Self::Xlsx(file) => crate::WorkbookView::xlsx(file).to_markdown_with_options(options),
            #[cfg(feature = "xlsb")]
            Self::Xlsb(file) => crate::WorkbookView::xlsb(file).to_markdown_with_options(options),
            #[cfg(feature = "ods")]
            Self::Ods(file) => crate::WorkbookView::ods(file).to_markdown_with_options(options),
            #[cfg(feature = "numbers")]
            Self::Numbers(_) => self.workbook()?.to_markdown_with_options(options),
            Self::Locked(locked) => Err(locked.read_error()),
            Self::Signed(signed) => signed.file().to_markdown_with_options(options),
            #[allow(
                unreachable_patterns,
                reason = "only formats without a Markdown projection remain"
            )]
            other => Err(unsupported_format(other.format())),
        }
    }
}

/// A format without a Markdown projection.
fn unsupported_format(format: Option<FileFormat>) -> Error {
    let error = Error::new(
        Code::UnsupportedCapability,
        "Markdown output is unavailable for this format",
    );
    match format {
        Some(format) => error.with_format(format),
        None => error,
    }
}

#[cfg(document_view)]
impl ToMarkdown for DocumentView<'_> {
    type Error = Error;

    /// Convert the document: optional YAML front matter, then every
    /// paragraph and table in document order, then DOCX note definitions.
    /// DOC, DOCX, RTF and ODT omit review comments and keep the selected text.
    /// A Pages document converts as [`File`] converts it.
    ///
    /// # Errors
    ///
    /// As the [crate documentation](crate#markdown) lists.
    fn to_markdown_with_options(&self, options: &MarkdownOptions) -> Result<String> {
        match self.inner() {
            #[cfg(feature = "pages")]
            crate::view::document::Inner::Pages { handle, .. } => {
                iwork::convert(handle, options).map_err(|error| in_format(error, FileFormat::Pages))
            },
            #[cfg(any(feature = "doc", feature = "docx", feature = "rtf", feature = "odt"))]
            #[allow(
                unreachable_patterns,
                reason = "Pages is the only document format in a pages-only build"
            )]
            _ => document::convert(self, options),
        }
    }
}

#[cfg(presentation_view)]
impl ToMarkdown for PresentationView<'_> {
    type Error = Error;

    /// Convert the presentation: optional YAML front matter, then one
    /// `# Slide N` section per slide. A Keynote presentation converts as
    /// [`File`] converts it.
    ///
    /// # Errors
    ///
    /// As the [crate documentation](crate#markdown) lists.
    fn to_markdown_with_options(&self, options: &MarkdownOptions) -> Result<String> {
        match self.inner() {
            #[cfg(feature = "keynote")]
            crate::view::presentation::Inner::Keynote { handle, .. } => {
                iwork::convert(handle, options)
                    .map_err(|error| in_format(error, FileFormat::Keynote))
            },
            #[cfg(any(feature = "ppt", feature = "pptx", feature = "odp"))]
            #[allow(
                unreachable_patterns,
                reason = "Keynote is the only presentation format in a keynote-only build"
            )]
            _ => presentation::convert(self, options),
        }
    }
}

#[cfg(any(feature = "doc", feature = "docx", feature = "rtf", feature = "odt"))]
impl ToMarkdown for crate::view::document::Paragraph {
    type Error = Error;

    /// Convert one paragraph without its package context. A DOCX paragraph
    /// whose hyperlinks, images or notes need the package is refused;
    /// convert the whole document for those.
    fn to_markdown_with_options(&self, options: &MarkdownOptions) -> Result<String> {
        let mut writer = writer::MarkdownWriter::new(*options);
        writer.write_paragraph(self)?;
        let mut text = writer.finish();
        if options.line_break_style == LineBreakStyle::Hard {
            if text.ends_with("\n\n") {
                text.truncate(text.len() - 2);
            }
        } else {
            text.truncate(text.trim_end().len());
        }
        Ok(text)
    }
}

#[cfg(any(feature = "doc", feature = "docx", feature = "rtf", feature = "odt"))]
impl ToMarkdown for crate::view::document::Run {
    type Error = Error;

    /// Convert one run with its direct formatting.
    fn to_markdown_with_options(&self, options: &MarkdownOptions) -> Result<String> {
        let mut writer = writer::MarkdownWriter::new(*options);
        writer.write_run(self)?;
        Ok(writer.finish())
    }
}

#[cfg(any(feature = "doc", feature = "docx", feature = "rtf", feature = "odt"))]
impl ToMarkdown for crate::view::document::Table {
    type Error = Error;

    /// Convert one table: a Markdown table, or HTML when cells are merged or
    /// the options ask for it.
    fn to_markdown_with_options(&self, options: &MarkdownOptions) -> Result<String> {
        let mut writer = writer::MarkdownWriter::new(*options);
        writer.write_table(self)?;
        Ok(writer.finish().trim_end().to_string())
    }
}

#[cfg(any(feature = "ppt", feature = "pptx", feature = "odp"))]
impl ToMarkdown for crate::view::presentation::Slide {
    type Error = Error;

    /// The slide's text, escaped; presentations format whole slides.
    fn to_markdown_with_options(&self, options: &MarkdownOptions) -> Result<String> {
        let text = presentation::slide_text(self, options)?;
        let mut output = String::new();
        presentation::write_slide_text(&mut output, &text, options);
        Ok(output)
    }
}

/// Refuse content Markdown cannot represent faithfully.
#[cfg(any(feature = "doc", feature = "docx", feature = "rtf", feature = "odt"))]
fn unrepresentable(message: impl Into<std::borrow::Cow<'static, str>>) -> Error {
    Error::new(Code::UnsupportedElement, message)
}

/// A failed internal invariant of the adapter.
#[cfg(any(feature = "doc", feature = "docx", feature = "rtf", feature = "odt"))]
fn invariant(message: &'static str) -> Error {
    Error::new(Code::InternalError, message)
}

/// A failed allocation of a bounded collection the adapter builds.
#[cfg(any(feature = "doc", feature = "docx", feature = "rtf", feature = "odt"))]
fn allocation(resource: &'static str, source: std::collections::TryReserveError) -> Error {
    Error::from(litchi_core::Error::Allocation { resource, source })
}

/// Output that needs a cargo feature this build lacks.
#[cfg(any(
    all(feature = "docx", not(feature = "equation")),
    all(
        not(feature = "yaml"),
        any(
            feature = "doc",
            feature = "docx",
            feature = "rtf",
            feature = "odt",
            feature = "ppt",
            feature = "pptx",
            feature = "odp",
            feature = "pages",
            feature = "keynote",
            feature = "xls",
            feature = "xlsx",
            feature = "xlsb",
            feature = "ods",
            feature = "numbers"
        )
    )
))]
fn feature_required(what: &str, feature: &'static str) -> Error {
    Error::new(
        Code::UnsupportedCapability,
        format!("{what} needs the `{feature}` cargo feature"),
    )
    .with_suggestion(format!("enable the `{feature}` cargo feature"))
}

/// The refusal of front matter in a build without `yaml`.
#[cfg(all(
    not(feature = "yaml"),
    any(
        feature = "doc",
        feature = "docx",
        feature = "rtf",
        feature = "odt",
        feature = "ppt",
        feature = "pptx",
        feature = "odp",
        feature = "pages",
        feature = "keynote",
        feature = "xls",
        feature = "xlsx",
        feature = "xlsb",
        feature = "ods",
        feature = "numbers"
    )
))]
fn yaml_required() -> Error {
    feature_required("Markdown front matter", "yaml")
}

/// The YAML front matter of `metadata`, or nothing when it has no data.
#[cfg(all(
    feature = "yaml",
    any(
        feature = "doc",
        feature = "docx",
        feature = "rtf",
        feature = "odt",
        feature = "ppt",
        feature = "pptx",
        feature = "odp",
        feature = "pages",
        feature = "keynote",
        feature = "xls",
        feature = "xlsx",
        feature = "xlsb",
        feature = "ods",
        feature = "numbers"
    )
))]
fn yaml_front_matter(metadata: &litchi_core::Metadata) -> Result<String> {
    if !metadata.has_data() {
        return Ok(String::new());
    }
    let yaml = serde_saphyr::to_string(metadata).map_err(|error| {
        Error::new(
            Code::InternalError,
            format!("the document properties cannot be serialized as YAML: {error}"),
        )
    })?;
    Ok(format!("---\n{yaml}---\n\n"))
}

/// Type an ODT read failure: the ODT leaf reports `litchi_core::Error`.
#[cfg(feature = "odt")]
fn odt_error(error: litchi_core::Error) -> Error {
    Error::from(error).with_format(FileFormat::Odt)
}

/// Name `format` on an error that does not name one yet.
#[cfg(any(
    feature = "doc",
    feature = "docx",
    feature = "rtf",
    feature = "odt",
    feature = "ppt",
    feature = "pptx",
    feature = "odp",
    feature = "pages",
    feature = "keynote",
    feature = "xls",
    feature = "xlsx",
    feature = "xlsb",
    feature = "ods",
    feature = "numbers"
))]
fn in_format(error: Error, format: FileFormat) -> Error {
    if error.format().is_some() {
        error
    } else {
        error.with_format(format)
    }
}
