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
#[cfg(any(document_view, presentation_view, workbook_view))]
mod inline;
#[cfg(any(feature = "pages", feature = "keynote"))]
mod iwork;
#[cfg(feature = "odt")]
mod odt_table;
#[cfg(any(feature = "ppt", feature = "pptx", feature = "odp"))]
mod presentation;
#[cfg(feature = "rtf")]
mod rtf;
#[cfg(any(document_view, workbook_view, feature = "keynote", feature = "pptx"))]
mod table;
#[cfg(any(
    workbook_view,
    feature = "pages",
    feature = "keynote",
    feature = "pptx"
))]
pub(crate) mod workbook;
#[cfg(any(feature = "doc", feature = "docx", feature = "rtf", feature = "odt"))]
mod writer;

#[cfg(test)]
mod tests;

use litchi_core::FileFormat;
pub use litchi_markdown::{EquationStyle, LineBreakStyle, MarkdownOptions, ToMarkdown};

#[cfg(document_view)]
use crate::DocumentView;
#[cfg(presentation_view)]
use crate::PresentationView;
use crate::{Code, Error, File, Result};

/// Convert a WMF, EMF or PICT image given its MIME type and bytes.
/// Return `None` to keep the original image.
pub type ImageConverter = fn(&str, &[u8]) -> Option<(&'static str, Vec<u8>)>;

/// How a whole-file Markdown export handles embedded resources.
#[derive(Debug, Default, Clone, Copy)]
#[non_exhaustive]
pub struct MarkdownExport {
    /// Collect images as relative files under `assets/` instead of data URIs.
    pub external_images: bool,
    /// Omit unlabeled missing images and links without visible text. Keep the label of a targetless link.
    pub omit_empty: bool,
    /// Skip an embedded equation's own preview when its LaTeX is rendered.
    /// By default previews are kept.
    pub omit_equation_previews: bool,
    /// Optional image conversion before encoding or collecting the image.
    pub convert_image: Option<ImageConverter>,
    /// Called once if an image or equation cannot be included within the export image budget.
    pub on_image_limit: Option<fn()>,
}

impl MarkdownExport {
    /// Call only for the preview belonging to this rendered equation.
    #[cfg(any(feature = "doc", all(feature = "docx", feature = "markdown-equations")))]
    fn omit_preview(&self, latex: &str) -> bool {
        self.omit_equation_previews && !latex.trim().is_empty()
    }

    /// Start with inline images, no conversion and empty elements preserved.
    #[must_use]
    pub fn new() -> Self {
        Self::default()
    }
}

#[cfg(any(document_view, workbook_view, presentation_view))]
#[derive(Default)]
struct ExportWarnings {
    image_limit: std::cell::Cell<bool>,
    #[cfg(feature = "rtf")]
    omitted_math: std::cell::Cell<Option<(usize, usize)>>,
    #[cfg(feature = "docx")]
    skipped_shapes: std::cell::Cell<usize>,
}

/// The document and the files its generated image links reference.
#[derive(Debug, Default)]
pub struct MarkdownOutput {
    /// Rendered Markdown.
    pub text: String,
    /// Relative paths and file contents in first-use order, deduplicated by content.
    pub assets: Vec<(String, Vec<u8>)>,
}

impl ToMarkdown for File {
    type Error = Error;

    /// Convert a workbook, document or presentation to Markdown, including
    /// Numbers, Pages and Keynote files. A [`File::Signed`] converts the
    /// file it wraps.
    ///
    /// # Errors
    ///
    /// Returns [`Code::UnsupportedCapability`] for formats without Markdown support,
    /// [`Code::DocumentProtected`] for a [`File::Locked`], and otherwise the
    /// errors the [crate documentation](crate#markdown) lists.
    fn to_markdown_with_options(&self, options: &MarkdownOptions) -> Result<String> {
        Ok(self.render_markdown(options, None)?.0.text)
    }
}

impl File {
    /// Render Markdown with optional image conversion and external resources.
    /// Embedded pictures are resolved at document, slide and sheet anchors.
    /// Missing images fall back
    /// to their labels unless omitted. No filesystem writes are performed.
    /// Use [`Self::export_markdown_with_warnings`] for a count of skipped DOCX shapes.
    ///
    /// # Errors
    ///
    /// Returns the same projection and read errors as [`ToMarkdown::to_markdown`].
    pub fn export_markdown(
        &self,
        options: &MarkdownOptions,
        export: &MarkdownExport,
    ) -> Result<MarkdownOutput> {
        Ok(self.export_markdown_with_warnings(options, export)?.0)
    }

    /// Like [`Self::export_markdown`], with an omission warning if the
    /// document contains DOCX drawing shapes without text, or a warning
    /// when RTF field results or subdocuments may show deleted text.
    ///
    /// # Errors
    ///
    /// Returns the same projection and read errors as [`Self::export_markdown`].
    pub fn export_markdown_with_warnings(
        &self,
        options: &MarkdownOptions,
        export: &MarkdownExport,
    ) -> Result<(MarkdownOutput, Vec<Error>)> {
        self.render_markdown(options, Some(export))
    }

    #[cfg_attr(
        not(any(document_view, presentation_view, workbook_view)),
        allow(
            clippy::only_used_in_recursion,
            reason = "only a signed file forwards options in a build without a Markdown projection"
        )
    )]
    fn render_markdown(
        &self,
        options: &MarkdownOptions,
        export: Option<&MarkdownExport>,
    ) -> Result<(MarkdownOutput, Vec<Error>)> {
        #[cfg(any(document_view, workbook_view, presentation_view))]
        let budget = inline::ImageBudget::new(export);
        #[cfg(any(workbook_view, feature = "pages", presentation_view))]
        let images = export.map(|_| &budget);
        let text = match self {
            #[cfg(feature = "docx")]
            Self::Docx(_) => document::convert(&self.document()?, options, &budget),
            #[cfg(feature = "doc")]
            Self::Doc(_) => document::convert(&self.document()?, options, &budget),
            #[cfg(feature = "rtf")]
            Self::Rtf(_) => document::convert(&self.document()?, options, &budget),
            #[cfg(feature = "odt")]
            Self::Odt(_) | Self::Oth(_) | Self::Odm(_) => {
                document::convert(&self.document()?, options, &budget)
            },
            #[cfg(feature = "pptx")]
            Self::Pptx(handle) => {
                presentation::convert(&PresentationView::pptx(handle), options, images)
            },
            #[cfg(feature = "ppt")]
            Self::Ppt(handle) => {
                presentation::convert(&PresentationView::ppt(handle), options, images)
            },
            #[cfg(feature = "odp")]
            Self::Odp(handle) => {
                presentation::convert(&PresentationView::odp(handle), options, images)
            },
            #[cfg(feature = "pages")]
            Self::Pages(handle) => iwork::convert(handle, options, images)
                .map_err(|error| in_format(error, FileFormat::Pages)),
            #[cfg(feature = "keynote")]
            Self::Keynote(handle) => iwork::convert(handle, options, images)
                .map_err(|error| in_format(error, FileFormat::Keynote)),
            #[cfg(feature = "numbers")]
            Self::Numbers(_) => self.workbook()?.render_markdown(options, images),
            #[cfg(feature = "xls")]
            Self::Xls(_) => self.workbook()?.render_markdown(options, images),
            #[cfg(feature = "xlsx")]
            Self::Xlsx(_) => self.workbook()?.render_markdown(options, images),
            #[cfg(feature = "xlsb")]
            Self::Xlsb(_) => self.workbook()?.render_markdown(options, images),
            #[cfg(feature = "ods")]
            Self::Ods(_) => self.workbook()?.render_markdown(options, images),
            Self::Locked(locked) => Err(locked.read_error()),
            Self::Signed(signed) => return signed.file().render_markdown(options, export),
            #[allow(
                unreachable_patterns,
                reason = "only formats without a Markdown projection remain"
            )]
            other => Err(unsupported_format(other.format())),
        }?;
        #[cfg(feature = "docx")]
        let warnings = match budget.warnings.skipped_shapes.get() {
            0 => Vec::new(),
            1 => vec![unrepresentable("skipped 1 DOCX drawing shape without text")],
            count => vec![unrepresentable(format!(
                "skipped {count} DOCX drawing shapes without text"
            ))],
        };
        #[cfg(not(feature = "docx"))]
        let warnings = Vec::new();
        #[cfg(feature = "rtf")]
        let warnings = if let Self::Rtf(rtf) = self {
            let mut warnings = warnings;
            if let Some(message) = rtf.package().deletion_warning() {
                warnings.push(unrepresentable(message));
            }
            if let Some((count, index)) = budget.warnings.omitted_math.get()
                && let Some(first) = rtf.document().equation_location(index)
            {
                warnings.push(crate::format::rtf::equation::omitted(count, first));
            }
            warnings
        } else {
            warnings
        };
        let output = MarkdownOutput {
            text,
            #[cfg(any(workbook_view, document_view, presentation_view))]
            assets: budget.into_assets(),
            #[cfg(not(any(workbook_view, document_view, presentation_view)))]
            assets: Vec::new(),
        };
        Ok((output, warnings))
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
                iwork::convert(handle, options, None)
                    .map_err(|error| in_format(error, FileFormat::Pages))
            },
            #[cfg(any(feature = "doc", feature = "docx", feature = "rtf", feature = "odt"))]
            #[allow(
                unreachable_patterns,
                reason = "Pages is the only document format in a pages-only build"
            )]
            _ => document::convert(self, options, &inline::ImageBudget::new(None)),
        }
    }
}

#[cfg(presentation_view)]
impl ToMarkdown for PresentationView<'_> {
    type Error = Error;

    /// Convert the presentation: optional YAML front matter, then one
    /// `# Slide N` section per slide. PPTX and Keynote retain slide
    /// tables in source order. Merged cells use HTML spans.
    ///
    /// # Errors
    ///
    /// As the [crate documentation](crate#markdown) lists.
    fn to_markdown_with_options(&self, options: &MarkdownOptions) -> Result<String> {
        match self.inner() {
            #[cfg(feature = "keynote")]
            crate::view::presentation::Inner::Keynote { handle, .. } => {
                iwork::convert(handle, options, None)
                    .map_err(|error| in_format(error, FileFormat::Keynote))
            },
            #[cfg(any(feature = "ppt", feature = "pptx", feature = "odp"))]
            #[allow(
                unreachable_patterns,
                reason = "Keynote is the only presentation format in a keynote-only build"
            )]
            _ => presentation::convert(self, options, None),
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
    all(feature = "docx", not(feature = "markdown-equations")),
    all(
        not(feature = "yaml"),
        any(document_view, presentation_view, workbook_view)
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
    any(document_view, presentation_view, workbook_view)
))]
fn yaml_required() -> Error {
    feature_required("Markdown front matter", "yaml")
}

/// The YAML front matter of `metadata`, or nothing when it has no data.
#[cfg(all(feature = "yaml", any(document_view, presentation_view, workbook_view)))]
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
#[cfg(any(document_view, presentation_view, workbook_view))]
fn in_format(error: Error, format: FileFormat) -> Error {
    if error.format().is_some() {
        error
    } else {
        error.with_format(format)
    }
}
