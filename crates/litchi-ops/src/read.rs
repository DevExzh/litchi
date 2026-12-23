//! Static File dispatch to unified read adapters.

use std::fmt;

use crate::node::Node;
use crate::path::IntoPath;
use crate::query::{IntoQuery, Matches, QueryArg};
use crate::view::{Mode, Options};
use crate::{Code, Error, Family, File, Result};
use litchi_core::FileFormat;
use litchi_core::{SequentialTextWriter, TextOutputError, TextOutputOptions, TextOutputReport};
use std::io::Write;

#[cfg(all(iwork_adapter, feature = "numbers", workbook_view))]
use litchi_core::sheet::{WorkbookTrait, Worksheet};

/// A line window applied to renderers whose native view adapter predates the
/// public bounded options API. It forwards selected chunks as they arrive and
/// stops the renderer after the requested window, so a large document is not
/// collected before the selected output is written.
struct LineWindow<'a, W: fmt::Write + ?Sized> {
    output: &'a mut W,
    next_line: u32,
    first: u32,
    last: Option<u32>,
    stopped: bool,
    sink_failed: bool,
}

impl<'a, W: fmt::Write + ?Sized> LineWindow<'a, W> {
    fn new(output: &'a mut W, options: &Options) -> Self {
        let first = options.start().unwrap_or(1);
        let last = match (options.end(), options.max_lines()) {
            (Some(end), Some(max)) => Some(end.min(first.saturating_add(max - 1))),
            (Some(end), None) => Some(end),
            (None, Some(max)) => Some(first.saturating_add(max - 1)),
            (None, None) => None,
        };
        Self {
            output,
            next_line: 1,
            first,
            last,
            stopped: false,
            sink_failed: false,
        }
    }

    fn selected(&self) -> bool {
        self.next_line >= self.first && self.last.is_none_or(|last| self.next_line <= last)
    }

    fn write_output(&mut self, text: &str) -> fmt::Result {
        self.output.write_str(text).inspect_err(|_| {
            self.sink_failed = true;
        })
    }

    fn emit_line(&mut self, line: &str, newline: bool) -> fmt::Result {
        if self.selected() {
            if !line.is_empty() {
                self.write_output(line)?;
            }
            if newline {
                self.write_output("\n")?;
            }
        }
        if newline {
            self.next_line = self.next_line.saturating_add(1);
            if self.last.is_some_and(|last| self.next_line > last) {
                self.stopped = true;
                return Err(fmt::Error);
            }
        }
        Ok(())
    }

    fn finish(&mut self) -> fmt::Result {
        if self.sink_failed {
            Err(fmt::Error)
        } else {
            Ok(())
        }
    }

    fn stopped(&self) -> bool {
        self.stopped
    }

    fn sink_failed(&self) -> bool {
        self.sink_failed
    }
}

impl<W: fmt::Write + ?Sized> fmt::Write for LineWindow<'_, W> {
    fn write_str(&mut self, text: &str) -> fmt::Result {
        if self.stopped {
            return Err(fmt::Error);
        }
        let mut start = 0;
        for (offset, byte) in text.bytes().enumerate() {
            if byte == b'\n' {
                if self.selected() {
                    self.write_output(&text[start..offset])?;
                }
                self.emit_line("", true)?;
                start = offset + 1;
            }
        }
        if self.selected() {
            self.write_output(&text[start..])?;
        }
        Ok(())
    }
}

#[cfg(document_view)]
fn has_native_document_sink(format: Option<FileFormat>) -> bool {
    match format {
        #[cfg(feature = "doc")]
        Some(FileFormat::Doc) => true,
        #[cfg(feature = "docx")]
        Some(FileFormat::Docx) => true,
        #[cfg(feature = "odt")]
        Some(FileFormat::Odt | FileFormat::Odm | FileFormat::Oth) => true,
        #[cfg(feature = "rtf")]
        Some(FileFormat::Rtf) => true,
        #[cfg(feature = "pages")]
        Some(FileFormat::Pages) => true,
        _ => false,
    }
}

#[cfg_attr(
    not(any(
        feature = "doc",
        feature = "docx",
        feature = "xlsx",
        feature = "pptx",
        feature = "ppt",
        feature = "xlsb",
        feature = "xls",
        feature = "rtf",
        feature = "ods",
        feature = "odt",
        feature = "odp",
        odf_objects,
        iwork_adapter
    )),
    allow(
        clippy::only_used_in_recursion,
        reason = "without a unified format adapter, arguments only pass through signed wrappers"
    )
)]
impl File {
    /// Stream plain text to a caller-owned sink under explicit output limits.
    ///
    /// Document paragraphs, presentation slides and worksheet rows are
    /// visited lazily. The sink receives partial output together with a typed
    /// error when decoding, limits or the sink itself fail.
    pub fn text_to<W: Write + ?Sized>(
        &self,
        output: &mut W,
        options: TextOutputOptions<'_>,
    ) -> std::result::Result<TextOutputReport, TextOutputError<Error>> {
        if let Self::Signed(signed) = self {
            return signed.file().text_to(output, options);
        }
        if let Self::Locked(locked) = self {
            let writer = SequentialTextWriter::new(output, options);
            return Err(writer.document_error(locked.read_error()));
        }
        #[cfg(document_view)]
        if self.family() == Some(Family::Document) {
            debug_assert!(has_native_document_sink(self.format()));
            let document = match self.document() {
                Ok(document) => document,
                Err(error) => {
                    let writer = SequentialTextWriter::new(output, options);
                    return Err(writer.document_error(error));
                },
            };
            return document.write_text_to(output, options);
        }
        #[cfg(presentation_view)]
        if self.family() == Some(Family::Presentation) {
            let presentation = match self.presentation() {
                Ok(presentation) => presentation,
                Err(error) => {
                    let writer = SequentialTextWriter::new(output, options);
                    return Err(writer.document_error(error));
                },
            };
            return presentation.write_text_to(output, options);
        }
        #[cfg(workbook_view)]
        if self.family() == Some(Family::Workbook) {
            let workbook = match self.workbook() {
                Ok(workbook) => workbook,
                Err(error) => {
                    let writer = SequentialTextWriter::new(output, options);
                    return Err(writer.document_error(error));
                },
            };
            return workbook.write_text_to(output, options);
        }

        if self.family() == Some(Family::Other) {
            #[cfg(odf_objects)]
            if let Self::Odg(handle)
            | Self::Odc(handle)
            | Self::Odi(handle)
            | Self::Odb(handle)
            | Self::Odf(handle) = self
            {
                return handle.write_text_to(output, options);
            }
            let writer = SequentialTextWriter::new(output, options);
            return Err(writer.document_error(Error::new(
                Code::UnsupportedCapability,
                "streaming text is unavailable for this file family",
            )));
        }

        let writer = SequentialTextWriter::new(output, options);
        Err(writer.document_error(Error::new(
            Code::UnsupportedCapability,
            "streaming text is unavailable for this file family",
        )))
    }

    /// Report available unified operations without reading document payloads.
    ///
    /// ```no_run
    /// # #[cfg(feature = "docx")]
    /// # {
    /// let file = litchi_ops::open("report.docx")?;
    /// assert!(file.capabilities().verb(litchi_ops::capabilities::Verb::Get).is_supported());
    /// # }
    /// # Ok::<(), litchi_ops::Error>(())
    /// ```
    #[must_use]
    pub fn capabilities(&self) -> crate::capabilities::Capabilities {
        crate::capabilities::Capabilities::for_file(self)
    }

    /// The document root, without entering its children.
    ///
    /// # Errors
    /// Returns source revision errors, `document_protected` for locked files,
    /// or `unsupported_capability` until the format's adapter is integrated.
    pub fn root(&self) -> Result<Node<'_>> {
        self.get("/")
    }

    /// Resolve a positional or semantic path to a typed node.
    /// Native identity selection requires [`crate::path::raw::path`].
    ///
    /// # Errors
    /// Returns `invalid_path` for malformed or non-admitted native paths,
    /// `path_not_found` for missing nodes, typed leaf errors for failed reads,
    /// and protection/capability errors as described by [`Self::root`].
    ///
    /// ```no_run
    /// # #[cfg(feature = "docx")]
    /// # {
    /// let file = litchi_ops::open("report.docx")?;
    /// use litchi_ops::{ElementKind, path::PathBuilder};
    /// let first = PathBuilder::root().child(ElementKind::Body).nth(ElementKind::Paragraph, 1);
    /// let paragraph = file.get(first)?;
    /// assert_eq!(paragraph.kind(), ElementKind::Paragraph);
    /// // The wire layer: path text.
    /// let same = file.get("/body/p[1]")?;
    /// # }
    /// # Ok::<(), litchi_ops::Error>(())
    /// ```
    pub fn get<'p>(&self, path: impl IntoPath<'p>) -> Result<Node<'_>> {
        match self {
            #[cfg(feature = "docx")]
            Self::Docx(handle) => {
                let path = path.into_path()?;
                crate::path::resolve::get(&crate::format::docx::Nav::new(handle), &path)
                    .map(Node::Docx)
            },
            #[cfg(feature = "doc")]
            Self::Doc(handle) => {
                let path = path.into_path()?;
                crate::path::resolve::get(&crate::format::doc::Nav::new(handle), &path)
                    .map(Node::Doc)
            },
            #[cfg(feature = "xlsx")]
            Self::Xlsx(handle) => {
                let path = path.into_path()?;
                crate::path::resolve::get(&crate::format::xlsx::Nav::new(handle), &path)
                    .map(Node::Xlsx)
            },
            #[cfg(feature = "pptx")]
            Self::Pptx(handle) => {
                let path = path.into_path()?;
                crate::path::resolve::get(&crate::format::pptx::Nav::new(handle), &path)
                    .map(|node| Node::Pptx(node.direct()))
            },
            #[cfg(feature = "ppt")]
            Self::Ppt(handle) => {
                let path = path.into_path()?;
                crate::path::resolve::get(&crate::format::ppt::Nav::new(handle), &path)
                    .map(Node::Ppt)
            },
            #[cfg(feature = "xlsb")]
            Self::Xlsb(handle) => {
                let path = path.into_path()?;
                crate::path::resolve::get(&crate::format::xlsb::Nav::new(handle), &path)
                    .map(Node::Xlsb)
            },
            #[cfg(feature = "xls")]
            Self::Xls(handle) => {
                let path = path.into_path()?;
                // Through the handle's sheet-step cache.
                crate::format::xls::get(handle, &path).map(Node::Xls)
            },
            #[cfg(feature = "rtf")]
            Self::Rtf(handle) => {
                let path = path.into_path()?;
                crate::path::resolve::get(&crate::format::rtf::Nav::new(handle), &path)
                    .map(Node::Rtf)
            },
            #[cfg(feature = "ods")]
            Self::Ods(handle) => {
                let path = path.into_path()?;
                crate::path::resolve::get(&crate::format::ods::Nav::new(handle), &path)
                    .map(Node::Ods)
            },
            #[cfg(feature = "odt")]
            Self::Odt(handle) | Self::Oth(handle) | Self::Odm(handle) => {
                let path = path.into_path()?;
                crate::path::resolve::get(&crate::format::odt::Nav::new(handle), &path)
                    .map(Node::Odt)
                    .map_err(|error| handle.retag(error))
            },
            #[cfg(feature = "odp")]
            Self::Odp(handle) => {
                let path = path.into_path()?;
                crate::path::resolve::get(&crate::format::odp::Nav::new(handle), &path)
                    .map(Node::Odp)
            },
            #[cfg(odf_objects)]
            Self::Odg(handle)
            | Self::Odc(handle)
            | Self::Odi(handle)
            | Self::Odb(handle)
            | Self::Odf(handle) => {
                let path = path.into_path()?;
                crate::format::odf_tree::get(handle, &path)
            },
            #[cfg(iwork_adapter)]
            Self::Pages(handle) | Self::Keynote(handle) | Self::Numbers(handle) => {
                let path = path.into_path()?;
                crate::format::iwork::get(handle, &path)
            },
            Self::Signed(signed) => signed.file().get(path),
            Self::Locked(locked) => Err(locked.read_error()),
            #[allow(unreachable_patterns)]
            other => Err(pending(other)),
        }
    }

    /// Resolve a path, returning `None` only when the target does not exist.
    ///
    /// # Errors
    /// As [`Self::get`], except a missing target is `Ok(None)`.
    pub fn find<'p>(&self, path: impl IntoPath<'p>) -> Result<Option<Node<'_>>> {
        match self {
            #[cfg(feature = "docx")]
            Self::Docx(handle) => {
                let path = path.into_path()?;
                crate::path::resolve::find(&crate::format::docx::Nav::new(handle), &path)
                    .map(|node| node.map(Node::Docx))
            },
            #[cfg(feature = "doc")]
            Self::Doc(handle) => {
                let path = path.into_path()?;
                crate::path::resolve::find(&crate::format::doc::Nav::new(handle), &path)
                    .map(|node| node.map(Node::Doc))
            },
            #[cfg(feature = "xlsx")]
            Self::Xlsx(handle) => {
                let path = path.into_path()?;
                crate::path::resolve::find(&crate::format::xlsx::Nav::new(handle), &path)
                    .map(|node| node.map(Node::Xlsx))
            },
            #[cfg(feature = "pptx")]
            Self::Pptx(handle) => {
                let path = path.into_path()?;
                crate::path::resolve::find(&crate::format::pptx::Nav::new(handle), &path)
                    .map(|node| node.map(Node::Pptx))
            },
            #[cfg(feature = "ppt")]
            Self::Ppt(handle) => {
                let path = path.into_path()?;
                crate::path::resolve::find(&crate::format::ppt::Nav::new(handle), &path)
                    .map(|node| node.map(Node::Ppt))
            },
            #[cfg(feature = "xlsb")]
            Self::Xlsb(handle) => {
                let path = path.into_path()?;
                crate::path::resolve::find(&crate::format::xlsb::Nav::new(handle), &path)
                    .map(|node| node.map(Node::Xlsb))
            },
            #[cfg(feature = "xls")]
            Self::Xls(handle) => {
                let path = path.into_path()?;
                crate::path::resolve::find(&crate::format::xls::Nav::new(handle), &path)
                    .map(|node| node.map(Node::Xls))
            },
            #[cfg(feature = "rtf")]
            Self::Rtf(handle) => {
                let path = path.into_path()?;
                crate::path::resolve::find(&crate::format::rtf::Nav::new(handle), &path)
                    .map(|node| node.map(Node::Rtf))
            },
            #[cfg(feature = "ods")]
            Self::Ods(handle) => {
                let path = path.into_path()?;
                crate::path::resolve::find(&crate::format::ods::Nav::new(handle), &path)
                    .map(|node| node.map(Node::Ods))
            },
            #[cfg(feature = "odt")]
            Self::Odt(handle) | Self::Oth(handle) | Self::Odm(handle) => {
                let path = path.into_path()?;
                crate::path::resolve::find(&crate::format::odt::Nav::new(handle), &path)
                    .map(|node| node.map(Node::Odt))
                    .map_err(|error| handle.retag(error))
            },
            #[cfg(feature = "odp")]
            Self::Odp(handle) => {
                let path = path.into_path()?;
                crate::path::resolve::find(&crate::format::odp::Nav::new(handle), &path)
                    .map(|node| node.map(Node::Odp))
            },
            #[cfg(odf_objects)]
            Self::Odg(handle)
            | Self::Odc(handle)
            | Self::Odi(handle)
            | Self::Odb(handle)
            | Self::Odf(handle) => {
                let path = path.into_path()?;
                crate::format::odf_tree::find(handle, &path)
            },
            #[cfg(iwork_adapter)]
            Self::Pages(handle) | Self::Keynote(handle) | Self::Numbers(handle) => {
                let path = path.into_path()?;
                crate::format::iwork::find(handle, &path)
            },
            Self::Signed(signed) => signed.file().find(path),
            Self::Locked(locked) => Err(locked.read_error()),
            #[allow(unreachable_patterns)]
            other => Err(pending(other)),
        }
    }

    /// Stream matching nodes in document order, optionally reusing a compiled plan.
    /// Payload traversal starts when the iterator is advanced. Native predicates require
    /// [`crate::query::raw::query`]. Unknown keys produce compile diagnostics.
    ///
    /// # Errors
    /// Returns typed selector, format, protection and capability errors before
    /// iteration. Lazy read errors are iterator items; an error ends iteration.
    ///
    /// ```no_run
    /// # #[cfg(feature = "docx")]
    /// # {
    /// let file = litchi_ops::open("report.docx")?;
    /// let first = file.query("p[style=Heading1]")?.first()?;
    /// # }
    /// # Ok::<(), litchi_ops::Error>(())
    /// ```
    pub fn query<'q>(&self, selector: impl IntoQuery<'q>) -> Result<Matches<'_, 'q>> {
        self.query_arg(selector.into_query())
    }

    /// The walk over any format, compiled once for all selector types. A file
    /// that cannot be read reports that before a malformed selector.
    #[inline(never)]
    fn query_arg<'q>(&self, selector: Result<QueryArg<'q>>) -> Result<Matches<'_, 'q>> {
        match self {
            #[cfg(feature = "docx")]
            Self::Docx(handle) => {
                crate::query::run(crate::format::docx::Nav::new(handle), selector?)
                    .map(Matches::docx)
            },
            #[cfg(feature = "doc")]
            Self::Doc(handle) => {
                crate::query::run(crate::format::doc::Nav::new(handle), selector?).map(Matches::doc)
            },
            #[cfg(feature = "xlsx")]
            Self::Xlsx(handle) => {
                crate::query::run(crate::format::xlsx::Nav::new(handle), selector?)
                    .map(Matches::xlsx)
            },
            #[cfg(feature = "pptx")]
            Self::Pptx(handle) => {
                crate::query::run(crate::format::pptx::Nav::new(handle), selector?)
                    .map(Matches::pptx)
            },
            #[cfg(feature = "ppt")]
            Self::Ppt(handle) => crate::format::ppt::Nav::new(handle)
                .query(selector?)
                .map(Matches::ppt),
            #[cfg(feature = "xlsb")]
            Self::Xlsb(handle) => {
                crate::query::run(crate::format::xlsb::Nav::new(handle), selector?)
                    .map(Matches::xlsb)
            },
            #[cfg(feature = "xls")]
            Self::Xls(handle) => {
                crate::query::run(crate::format::xls::Nav::new(handle), selector?).map(Matches::xls)
            },
            #[cfg(feature = "rtf")]
            Self::Rtf(handle) => {
                crate::query::run(crate::format::rtf::Nav::new(handle), selector?).map(Matches::rtf)
            },
            #[cfg(feature = "ods")]
            Self::Ods(handle) => {
                crate::query::run(crate::format::ods::Nav::new(handle), selector?).map(Matches::ods)
            },
            #[cfg(feature = "odt")]
            Self::Odt(handle) | Self::Oth(handle) | Self::Odm(handle) => selector
                .and_then(|query| crate::query::run(crate::format::odt::Nav::new(handle), query))
                .map(Matches::odt)
                .map_err(|error| handle.retag(error)),
            #[cfg(feature = "odp")]
            Self::Odp(handle) => {
                crate::query::run(crate::format::odp::Nav::new(handle), selector?).map(Matches::odp)
            },
            #[cfg(odf_objects)]
            Self::Odg(handle)
            | Self::Odc(handle)
            | Self::Odi(handle)
            | Self::Odb(handle)
            | Self::Odf(handle) => {
                crate::format::odf_tree::query(handle, selector?).map(Matches::object)
            },
            #[cfg(iwork_adapter)]
            Self::Pages(handle) | Self::Keynote(handle) | Self::Numbers(handle) => {
                crate::format::iwork::query(handle, selector?).map(Matches::iwork)
            },
            Self::Signed(signed) => signed.file().query_arg(selector),
            Self::Locked(locked) => Err(locked.read_error()),
            #[allow(unreachable_patterns)]
            other => Err(pending(other)),
        }
    }

    /// Render a view, unbounded: text, annotated text, outline or
    /// statistics, or the `issues` view of [`Self::validate`]'s findings.
    ///
    /// Every format renders the text, annotated, outline and stats views.
    /// The `issues` view renders for every format with a structural
    /// validator (OOXML, the legacy binary formats, RTF and OpenDocument)
    /// and is refused for iWork. DOC also renders the `forms` view of its
    /// legacy text, checkbox and drop-down fields. [`Self::capabilities`]
    /// reports the available views for each format.
    ///
    /// # Errors
    /// Returns typed read/protection errors, and `unsupported_capability`
    /// for a mode the format does not render.
    pub fn view(&self, mode: Mode) -> Result<String> {
        self.view_with(mode, &Options::default())
    }

    /// Render a view within the bounds of `options`: a page of lines, at
    /// most so many lines, or for a workbook some columns or one rectangle
    /// of one sheet.
    ///
    /// ```no_run
    /// use litchi_ops::view::{Mode, Options};
    ///
    /// # fn main() -> litchi_ops::Result<()> {
    /// let file = litchi_ops::open("report.docx")?;
    /// let page = Options::builder().start(11).end(20).build()?;
    /// println!("{}", file.view_with(Mode::Text, &page)?);
    /// # Ok(())
    /// # }
    /// ```
    ///
    /// # Errors
    /// As [`Self::view`]; `invalid_argument` for columns or a range on a
    /// document or presentation, and `unsupported_capability` for a bound
    /// that a format's renderer cannot apply. Legacy document and object
    /// renderers apply line bounds through the streaming sink; workbook
    /// renderers apply cell selections natively.
    pub fn view_with(&self, mode: Mode, options: &Options) -> Result<String> {
        let mut output = String::new();
        self.view_to_with(mode, options, &mut output)?;
        Ok(output)
    }

    /// Build a typed JSON view without serializing through an intermediate string.
    ///
    /// # Errors
    /// As [`Self::view`]. Serialize the returned value with any serde serializer.
    pub fn view_json(&self, mode: Mode) -> Result<crate::view::Json<'_>> {
        self.view_json_with(mode, &Options::default())
    }

    /// Build a typed JSON view within the bounds of `options`.
    ///
    /// # Errors
    /// As [`Self::view_with`].
    pub fn view_json_with(&self, mode: Mode, options: &Options) -> Result<crate::view::Json<'_>> {
        self.check_view_options(mode, options)?;
        #[cfg(all(iwork_adapter, feature = "numbers", workbook_view))]
        if matches!(self, Self::Numbers(_))
            && (options.columns().is_some() || options.range().is_some())
        {
            return Err(Error::new(
                Code::UnsupportedCapability,
                "Numbers structured views do not support worksheet column or range selection",
            )
            .with_format(FileFormat::Numbers)
            .with_suggestion("use `view_with` for a bounded textual view"));
        }
        if self.needs_generic_line_window(mode, options) {
            return Err(Error::new(
                Code::UnsupportedCapability,
                "bounded JSON is unavailable for this renderer",
            )
            .with_suggestion("use `view_with` for a bounded textual view"));
        }
        if mode == Mode::Issues && crate::view::issues::renders(self) {
            return crate::view::issues::view_json(self, options).map(crate::view::Json::issues);
        }
        match self {
            #[cfg(feature = "doc")]
            Self::Doc(handle) => {
                crate::format::doc::views::view_json(handle, mode).map(crate::view::Json::doc)
            },
            #[cfg(feature = "docx")]
            Self::Docx(handle) => crate::format::docx::views::view_json(handle, mode, options)
                .map(crate::view::Json::docx),
            #[cfg(feature = "xlsx")]
            Self::Xlsx(handle) => {
                crate::format::xlsx::view_json(handle, mode, options).map(crate::view::Json::xlsx)
            },
            #[cfg(feature = "pptx")]
            Self::Pptx(handle) => {
                crate::format::pptx::view_json(handle, mode, options).map(crate::view::Json::pptx)
            },
            #[cfg(feature = "ppt")]
            Self::Ppt(handle) => {
                crate::format::ppt::view_json(handle, mode, options).map(crate::view::Json::ppt)
            },
            #[cfg(feature = "xlsb")]
            Self::Xlsb(handle) => {
                crate::format::xlsb::view_json(handle, mode, options).map(crate::view::Json::xlsb)
            },
            #[cfg(feature = "xls")]
            Self::Xls(handle) => {
                crate::format::xls::view_json(handle, mode, options).map(crate::view::Json::xls)
            },
            #[cfg(feature = "rtf")]
            Self::Rtf(handle) => {
                crate::format::rtf::views::view_json(handle, mode).map(crate::view::Json::rtf)
            },
            #[cfg(feature = "ods")]
            Self::Ods(handle) => {
                crate::format::ods::view_json(handle, mode, options).map(crate::view::Json::ods)
            },
            #[cfg(feature = "odt")]
            Self::Odt(handle) | Self::Oth(handle) | Self::Odm(handle) => {
                crate::format::odt::views::view_json(handle, mode).map(crate::view::Json::odt)
            },
            #[cfg(feature = "odp")]
            Self::Odp(handle) => crate::format::odp::views::view_json(handle, mode, options)
                .map(crate::view::Json::odp),
            #[cfg(odf_objects)]
            Self::Odg(handle)
            | Self::Odc(handle)
            | Self::Odi(handle)
            | Self::Odb(handle)
            | Self::Odf(handle) => crate::format::odf_tree::views::view_json(handle, mode)
                .map(crate::view::Json::object),
            #[cfg(iwork_adapter)]
            Self::Pages(handle) | Self::Keynote(handle) | Self::Numbers(handle) => {
                crate::format::iwork::views::view_json(handle, mode).map(crate::view::Json::iwork)
            },
            Self::Signed(signed) => signed.file().view_json_with(mode, options),
            Self::Locked(locked) => Err(locked.read_error()),
            #[allow(unreachable_patterns)]
            other => Err(pending(other)),
        }
    }

    /// Stream a document view into a text sink. An error may leave partial output.
    ///
    /// # Errors
    /// As [`Self::view`], with `io_error` when the sink rejects output.
    pub fn view_to<W: fmt::Write>(&self, mode: Mode, output: &mut W) -> Result<()> {
        self.view_to_with(mode, &Options::default(), output)
    }

    /// Stream a view within the bounds of `options` into a text sink. An
    /// error may leave partial output.
    ///
    /// # Errors
    /// As [`Self::view_with`], with `io_error` when the sink rejects output.
    pub fn view_to_with<W: fmt::Write>(
        &self,
        mode: Mode,
        options: &Options,
        output: &mut W,
    ) -> Result<()> {
        self.check_view_options(mode, options)?;
        if let Self::Signed(signed) = self {
            return signed.file().view_to_with(mode, options, output);
        }
        if self.needs_generic_line_window(mode, options) {
            let mut window = LineWindow::new(output, options);
            let result = self.view_to_with_inner(mode, options, &mut window);
            if window.sink_failed() {
                let error = Error::new(Code::IoError, "the view output sink refused to write");
                return Err(match self.format() {
                    Some(format) => error.with_format(format),
                    None => error,
                });
            }
            if window.stopped() {
                match result {
                    Ok(()) => return Ok(()),
                    Err(error) if is_window_stop(&error) => return Ok(()),
                    Err(error) => return Err(error),
                }
            }
            result?;
            window
                .finish()
                .map_err(|_| Error::new(Code::IoError, "the view output sink refused to write"))?;
            return Ok(());
        }
        self.view_to_with_inner(mode, options, output)
    }

    fn view_to_with_inner<W: fmt::Write>(
        &self,
        mode: Mode,
        options: &Options,
        output: &mut W,
    ) -> Result<()> {
        #[cfg(all(iwork_adapter, feature = "numbers", workbook_view))]
        if matches!(self, Self::Numbers(_))
            && matches!(mode, Mode::Text | Mode::Annotated)
            && (options.range().is_some() || options.columns().is_some())
        {
            return self.write_numbers_selection(mode, options, output);
        }
        if mode == Mode::Issues && crate::view::issues::renders(self) {
            return crate::view::issues::view_to(self, options, output);
        }
        match self {
            #[cfg(feature = "docx")]
            Self::Docx(handle) => {
                crate::format::docx::views::view_to(handle, mode, options, output)
            },
            #[cfg(feature = "doc")]
            Self::Doc(handle) => crate::format::doc::views::view_to(handle, mode, output),
            #[cfg(feature = "xlsx")]
            Self::Xlsx(handle) => crate::format::xlsx::view_to(handle, mode, options, output),
            #[cfg(feature = "pptx")]
            Self::Pptx(handle) => crate::format::pptx::view_to(handle, mode, options, output),
            #[cfg(feature = "ppt")]
            Self::Ppt(handle) => crate::format::ppt::view_to(handle, mode, options, output),
            #[cfg(feature = "xlsb")]
            Self::Xlsb(handle) => crate::format::xlsb::view_to(handle, mode, options, output),
            #[cfg(feature = "xls")]
            Self::Xls(handle) => crate::format::xls::view_to(handle, mode, options, output),
            #[cfg(feature = "rtf")]
            Self::Rtf(handle) => crate::format::rtf::views::view_to(handle, mode, output),
            #[cfg(feature = "odt")]
            Self::Odt(handle) | Self::Oth(handle) | Self::Odm(handle) => {
                crate::format::odt::views::view_to(handle, mode, output)
            },
            #[cfg(feature = "ods")]
            Self::Ods(handle) => crate::format::ods::view_to(handle, mode, options, output),
            #[cfg(feature = "odp")]
            Self::Odp(handle) => crate::format::odp::views::view_to(handle, mode, options, output),
            #[cfg(odf_objects)]
            Self::Odg(handle)
            | Self::Odc(handle)
            | Self::Odi(handle)
            | Self::Odb(handle)
            | Self::Odf(handle) => crate::format::odf_tree::views::view_to(handle, mode, output),
            #[cfg(iwork_adapter)]
            Self::Pages(handle) | Self::Keynote(handle) | Self::Numbers(handle) => {
                crate::format::iwork::views::view_to(handle, mode, output)
            },
            Self::Signed(signed) => signed.file().view_to_with_inner(mode, options, output),
            Self::Locked(locked) => Err(locked.read_error()),
            #[allow(unreachable_patterns)]
            other => Err(pending(other)),
        }
    }

    #[cfg(all(iwork_adapter, feature = "numbers", workbook_view))]
    fn write_numbers_selection<W: fmt::Write + ?Sized>(
        &self,
        mode: Mode,
        options: &Options,
        output: &mut W,
    ) -> Result<()> {
        let workbook = self.workbook()?;
        let selected_range = options.range();
        let selected_sheet = selected_range.map(|range| range.sheet());
        let selected_columns = options.columns();
        for index in 0..workbook.worksheet_count()? {
            let worksheet = workbook.worksheet_by_index(index)?;
            if selected_sheet.is_some_and(|name| !worksheet.name().eq_ignore_ascii_case(name)) {
                continue;
            }
            let (first_column, first_row, last_column, last_row) = selected_range
                .map(|range| {
                    let (first_column, first_row) = range.first();
                    let (last_column, last_row) = range.last();
                    (first_column, first_row, last_column, last_row)
                })
                .unwrap_or((0, 0, u32::MAX, u32::MAX));
            let last_row = last_row.min(worksheet.row_count().saturating_sub(1) as u32);
            for row_index in first_row..=last_row {
                if row_index as usize >= worksheet.row_count() {
                    break;
                }
                let row = worksheet.row(row_index as usize)?;
                let mut wrote_cell = false;
                if mode == Mode::Annotated {
                    output
                        .write_str(worksheet.name())
                        .map_err(|_| view_sink_error(self.format()))?;
                    output
                        .write_str("!")
                        .map_err(|_| view_sink_error(self.format()))?;
                }
                for (column, value) in row.iter().enumerate() {
                    let column = column as u32;
                    if column < first_column || column > last_column {
                        continue;
                    }
                    if selected_columns.is_some_and(|columns| {
                        !columns.iter().any(|selected| selected.index() == column)
                    }) {
                        continue;
                    }
                    if wrote_cell {
                        output
                            .write_str("\t")
                            .map_err(|_| view_sink_error(self.format()))?;
                    }
                    write_cell_value(output, value, self.format())?;
                    wrote_cell = true;
                }
                if wrote_cell || mode == Mode::Annotated {
                    output
                        .write_str("\n")
                        .map_err(|_| view_sink_error(self.format()))?;
                }
            }
        }
        Ok(())
    }
}

fn is_window_stop(error: &Error) -> bool {
    error.code() == Code::IoError && error.message().contains("sink")
}

#[cfg(all(iwork_adapter, feature = "numbers", workbook_view))]
fn write_cell_value<W: fmt::Write + ?Sized>(
    output: &mut W,
    value: &litchi_core::sheet::CellValue,
    format: Option<FileFormat>,
) -> Result<()> {
    let text = match value {
        litchi_core::sheet::CellValue::Empty => "".to_owned(),
        litchi_core::sheet::CellValue::Bool(value) => value.to_string(),
        litchi_core::sheet::CellValue::Int(value) => value.to_string(),
        litchi_core::sheet::CellValue::Float(value)
        | litchi_core::sheet::CellValue::DateTime(value) => value.to_string(),
        litchi_core::sheet::CellValue::String(value)
        | litchi_core::sheet::CellValue::Error(value) => value.clone(),
        litchi_core::sheet::CellValue::Formula {
            formula,
            cached_value,
            ..
        } => {
            if let Some(cached_value) = cached_value.as_deref() {
                return write_cell_value(output, cached_value, format);
            }
            formula.clone()
        },
    };
    output.write_str(&text).map_err(|_| view_sink_error(format))
}

#[cfg(all(iwork_adapter, feature = "numbers", workbook_view))]
fn view_sink_error(format: Option<FileFormat>) -> Error {
    let error = Error::new(Code::IoError, "the view output sink refused to write");
    match format {
        Some(format) => error.with_format(format),
        None => error,
    }
}

impl File {
    fn needs_generic_line_window(&self, mode: Mode, options: &Options) -> bool {
        if options.start().is_none() && options.end().is_none() && options.max_lines().is_none() {
            return false;
        }
        if !matches!(mode, Mode::Text | Mode::Annotated) {
            return false;
        }
        match self {
            #[cfg(feature = "doc")]
            Self::Doc(_) => true,
            #[cfg(feature = "rtf")]
            Self::Rtf(_) => true,
            #[cfg(feature = "odt")]
            Self::Odt(_) | Self::Oth(_) | Self::Odm(_) => true,
            #[cfg(odf_objects)]
            Self::Odg(_) | Self::Odc(_) | Self::Odi(_) | Self::Odb(_) | Self::Odf(_) => true,
            #[cfg(iwork_adapter)]
            Self::Pages(_) | Self::Keynote(_) | Self::Numbers(_) => true,
            _ => false,
        }
    }

    /// Validate bounded view options and reject combinations the renderer
    /// cannot honor.
    fn check_view_options(&self, mode: Mode, options: &Options) -> Result<()> {
        if mode == Mode::Issues {
            if options.columns().is_some() || options.range().is_some() {
                return Err(Error::new(
                    Code::InvalidArgument,
                    "worksheet columns and ranges do not apply to the issues view",
                ));
            }
            // The issues view pages findings for every validating format;
            // iWork has no validator.
            return match self.format() {
                Some(format @ (FileFormat::Pages | FileFormat::Keynote | FileFormat::Numbers)) => {
                    Err(Error::new(
                        Code::UnsupportedCapability,
                        "the `issues` view needs a structural validator this format does not have",
                    )
                    .with_format(format)
                    .with_suggestion("use the text, annotated, outline or stats view"))
                },
                _ => Ok(()),
            };
        }
        if matches!(mode, Mode::Outline | Mode::Stats) && !options.is_unbounded() {
            return Err(Error::new(
                Code::InvalidArgument,
                "the outline and stats views summarize the whole file and take no view options",
            )
            .with_suggestion("bound the text or annotated view instead"));
        }
        if options.columns().is_some() || options.range().is_some() {
            if self.family() != Some(Family::Workbook) {
                return Err(Error::new(
                    Code::InvalidArgument,
                    "worksheet columns and ranges apply only to workbook views",
                ));
            }
            if matches!(self.format(), Some(FileFormat::Pages | FileFormat::Keynote))
                || (self.format() == Some(FileFormat::Numbers)
                    && !matches!(mode, Mode::Text | Mode::Annotated))
            {
                let mut error = Error::new(
                    Code::UnsupportedCapability,
                    "worksheet columns and ranges are not supported for iWork views",
                );
                if let Some(format) = self.format() {
                    error = error.with_format(format);
                }
                return Err(error);
            }
        }
        #[cfg(workbook_view)]
        if let Some(range) = options.range()
            && self.family() == Some(Family::Workbook)
        {
            let names = self.workbook()?.worksheet_names()?;
            if !names
                .iter()
                .any(|name| name.eq_ignore_ascii_case(range.sheet()))
            {
                let error = Error::new(
                    Code::NotFound,
                    "the view range names a sheet the workbook does not have",
                );
                return Err(match self.format() {
                    Some(format) => error.with_format(format),
                    None => error,
                });
            }
        }
        Ok(())
    }
}

fn pending(file: &File) -> Error {
    file.capabilities().refusal()
}

/// The formats whose unified-read adapter has landed.
///
/// Matches on it are exhaustive, so an adapter added here without its arms
/// does not compile.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub(crate) enum Adapter {
    /// Legacy binary Word (`.doc`).
    #[cfg(feature = "doc")]
    Doc,
    /// WordprocessingML.
    #[cfg(feature = "docx")]
    Docx,
    /// SpreadsheetML.
    #[cfg(feature = "xlsx")]
    Xlsx,
    #[cfg(feature = "pptx")]
    Pptx,
    #[cfg(feature = "ppt")]
    Ppt,
    /// OpenDocument Text (`.odt`, tier-3 adapter).
    #[cfg(feature = "odt")]
    Odt,
    #[cfg(feature = "xlsb")]
    Xlsb,
    #[cfg(feature = "xls")]
    Xls,
    /// Rich Text Format (`.rtf`, tier-3 read adapter).
    #[cfg(feature = "rtf")]
    Rtf,
    /// OpenDocument Spreadsheet (`.ods`, tier-3 adapter).
    #[cfg(feature = "ods")]
    Ods,
    /// OpenDocument Presentation (`.odp`).
    #[cfg(feature = "odp")]
    Odp,
    /// OpenDocument drawing (`.odg`, object-tree adapter).
    #[cfg(feature = "odg")]
    Odg,
    /// OpenDocument chart (`.odc`).
    #[cfg(feature = "odc")]
    Odc,
    /// OpenDocument image (`.odi`).
    #[cfg(feature = "odi")]
    Odi,
    /// OpenDocument database (`.odb`).
    #[cfg(feature = "odb")]
    Odb,
    /// OpenDocument formula (`.odf`).
    #[cfg(feature = "odf-formula")]
    OdfFormula,
    /// Apple Pages (`.pages`, iWork object-tree adapter).
    #[cfg(feature = "pages")]
    Pages,
    /// Apple Keynote (`.key`).
    #[cfg(feature = "keynote")]
    Keynote,
    /// Apple Numbers (`.numbers`).
    #[cfg(feature = "numbers")]
    Numbers,
}

impl Adapter {
    /// The adapter of `format`, when it has landed and its cargo feature is
    /// on.
    pub(crate) const fn of(format: FileFormat) -> Option<Self> {
        match format {
            #[cfg(feature = "doc")]
            FileFormat::Doc => Some(Self::Doc),
            #[cfg(feature = "docx")]
            FileFormat::Docx => Some(Self::Docx),
            #[cfg(feature = "xlsx")]
            FileFormat::Xlsx => Some(Self::Xlsx),
            #[cfg(feature = "odt")]
            FileFormat::Odt => Some(Self::Odt),
            // The ODF text-family formats share the ODT adapter.
            #[cfg(feature = "oth")]
            FileFormat::Oth => Some(Self::Odt),
            #[cfg(feature = "odm")]
            FileFormat::Odm => Some(Self::Odt),
            #[cfg(feature = "pptx")]
            FileFormat::Pptx => Some(Self::Pptx),
            #[cfg(feature = "ppt")]
            FileFormat::Ppt => Some(Self::Ppt),
            #[cfg(feature = "xlsb")]
            FileFormat::Xlsb => Some(Self::Xlsb),
            #[cfg(feature = "xls")]
            FileFormat::Xls => Some(Self::Xls),
            #[cfg(feature = "rtf")]
            FileFormat::Rtf => Some(Self::Rtf),
            #[cfg(feature = "ods")]
            FileFormat::Ods => Some(Self::Ods),
            #[cfg(feature = "odp")]
            FileFormat::Odp => Some(Self::Odp),
            #[cfg(feature = "odg")]
            FileFormat::Odg => Some(Self::Odg),
            #[cfg(feature = "odc")]
            FileFormat::Odc => Some(Self::Odc),
            #[cfg(feature = "odi")]
            FileFormat::Odi => Some(Self::Odi),
            #[cfg(feature = "odb")]
            FileFormat::Odb => Some(Self::Odb),
            #[cfg(feature = "odf-formula")]
            FileFormat::Odf => Some(Self::OdfFormula),
            #[cfg(feature = "pages")]
            FileFormat::Pages => Some(Self::Pages),
            #[cfg(feature = "keynote")]
            FileFormat::Keynote => Some(Self::Keynote),
            #[cfg(feature = "numbers")]
            FileFormat::Numbers => Some(Self::Numbers),
            _ => None,
        }
    }

    /// The format the adapter reads.
    pub(crate) const fn format(self) -> FileFormat {
        match self {
            #[cfg(feature = "doc")]
            Self::Doc => FileFormat::Doc,
            #[cfg(feature = "docx")]
            Self::Docx => FileFormat::Docx,
            #[cfg(feature = "odt")]
            Self::Odt => FileFormat::Odt,
            #[cfg(feature = "xlsx")]
            Self::Xlsx => FileFormat::Xlsx,
            #[cfg(feature = "pptx")]
            Self::Pptx => FileFormat::Pptx,
            #[cfg(feature = "ppt")]
            Self::Ppt => FileFormat::Ppt,
            #[cfg(feature = "xlsb")]
            Self::Xlsb => FileFormat::Xlsb,
            #[cfg(feature = "xls")]
            Self::Xls => FileFormat::Xls,
            #[cfg(feature = "rtf")]
            Self::Rtf => FileFormat::Rtf,
            #[cfg(feature = "ods")]
            Self::Ods => FileFormat::Ods,
            #[cfg(feature = "odp")]
            Self::Odp => FileFormat::Odp,
            #[cfg(feature = "odg")]
            Self::Odg => FileFormat::Odg,
            #[cfg(feature = "odc")]
            Self::Odc => FileFormat::Odc,
            #[cfg(feature = "odi")]
            Self::Odi => FileFormat::Odi,
            #[cfg(feature = "odb")]
            Self::Odb => FileFormat::Odb,
            #[cfg(feature = "odf-formula")]
            Self::OdfFormula => FileFormat::Odf,
            #[cfg(feature = "pages")]
            Self::Pages => FileFormat::Pages,
            #[cfg(feature = "keynote")]
            Self::Keynote => FileFormat::Keynote,
            #[cfg(feature = "numbers")]
            Self::Numbers => FileFormat::Numbers,
        }
    }

    /// The format's family, which names its element vocabulary.
    pub(crate) const fn family(self) -> Family {
        Family::of(self.format())
    }
}

/// Runs `$body` with `$spec` bound to the `&'static FormatSpec<Kind>` of
/// `$adapter`: the one table its resolver, query compiler, node view and
/// capability report read. Static dispatch: one arm per adapter,
/// monomorphic in each.
macro_rules! with_spec {
    ($adapter:expr, $spec:ident => $body:expr) => {
        match $adapter {
            #[cfg(feature = "doc")]
            $crate::read::Adapter::Doc => {
                let $spec = &$crate::format::doc::SPEC;
                $body
            },
            #[cfg(feature = "docx")]
            $crate::read::Adapter::Docx => {
                let $spec = &$crate::format::docx::SPEC;
                $body
            },
            #[cfg(feature = "xlsx")]
            $crate::read::Adapter::Xlsx => {
                let $spec = &$crate::format::xlsx::SPEC;
                $body
            },
            #[cfg(feature = "pptx")]
            $crate::read::Adapter::Pptx => {
                let $spec = &$crate::format::pptx::SPEC;
                $body
            },
            #[cfg(feature = "ppt")]
            $crate::read::Adapter::Ppt => {
                let $spec = &$crate::format::ppt::SPEC;
                $body
            },
            #[cfg(feature = "xlsb")]
            $crate::read::Adapter::Xlsb => {
                let $spec = &$crate::format::xlsb::SPEC;
                $body
            },
            #[cfg(feature = "xls")]
            $crate::read::Adapter::Xls => {
                let $spec = &$crate::format::xls::SPEC;
                $body
            },
            #[cfg(feature = "rtf")]
            $crate::read::Adapter::Rtf => {
                let $spec = &$crate::format::rtf::SPEC;
                $body
            },
            #[cfg(feature = "ods")]
            $crate::read::Adapter::Ods => {
                let $spec = &$crate::format::ods::SPEC;
                $body
            },
            #[cfg(feature = "odt")]
            $crate::read::Adapter::Odt => {
                let $spec = &$crate::format::odt::SPEC;
                $body
            },
            #[cfg(feature = "odp")]
            $crate::read::Adapter::Odp => {
                let $spec = &$crate::format::odp::SPEC;
                $body
            },
            #[cfg(feature = "odg")]
            $crate::read::Adapter::Odg => {
                let $spec = &$crate::format::odf_tree::odg::SPEC;
                $body
            },
            #[cfg(feature = "odc")]
            $crate::read::Adapter::Odc => {
                let $spec = &$crate::format::odf_tree::odc::SPEC;
                $body
            },
            #[cfg(feature = "odi")]
            $crate::read::Adapter::Odi => {
                let $spec = &$crate::format::odf_tree::odi::SPEC;
                $body
            },
            #[cfg(feature = "odb")]
            $crate::read::Adapter::Odb => {
                let $spec = &$crate::format::odf_tree::odb::SPEC;
                $body
            },
            #[cfg(feature = "odf-formula")]
            $crate::read::Adapter::OdfFormula => {
                let $spec = &$crate::format::odf_tree::formula::SPEC;
                $body
            },
            #[cfg(feature = "pages")]
            $crate::read::Adapter::Pages => {
                let $spec = &$crate::format::iwork::pages::SPEC;
                $body
            },
            #[cfg(feature = "keynote")]
            $crate::read::Adapter::Keynote => {
                let $spec = &$crate::format::iwork::keynote::SPEC;
                $body
            },
            #[cfg(feature = "numbers")]
            $crate::read::Adapter::Numbers => {
                let $spec = &$crate::format::iwork::numbers::SPEC;
                $body
            },
        }
    };
}

pub(crate) use with_spec;

#[cfg(test)]
mod line_window_tests {
    use super::{LineWindow, Options};
    use std::fmt::Write as _;

    #[test]
    fn selects_split_lines_and_keeps_a_final_partial_line() {
        let options = Options::builder().start(2).max_lines(3).build().unwrap();
        let mut output = String::new();
        {
            let mut window = LineWindow::new(&mut output, &options);
            window.write_str("one\nt").unwrap();
            window.write_str("wo\nthree\nf").unwrap();
            window.write_str("our").unwrap();
            window.finish().unwrap();
        }
        assert_eq!(output, "two\nthree\nfour");
    }

    #[test]
    fn discards_an_unselected_large_line_without_buffering_it() {
        #[derive(Default)]
        struct Recording {
            output: String,
            largest_write: usize,
        }

        impl std::fmt::Write for Recording {
            fn write_str(&mut self, text: &str) -> std::fmt::Result {
                self.largest_write = self.largest_write.max(text.len());
                self.output.push_str(text);
                Ok(())
            }
        }

        let options = Options::builder().start(2).end(2).build().unwrap();
        let skipped = "x".repeat(1024 * 1024);
        let input = format!("{skipped}\nselected\nignored\n");
        let mut sink = Recording::default();
        {
            let mut window = LineWindow::new(&mut sink, &options);
            window.write_str(&input).unwrap_err();
            assert!(window.stopped());
            assert!(!window.sink_failed());
        }
        assert_eq!(sink.output, "selected\n");
        assert!(sink.largest_write < 32, "{}", sink.largest_write);
    }

    #[test]
    fn a_failing_sink_is_not_mistaken_for_the_window_stop() {
        struct Rejecting {
            output: String,
        }

        impl std::fmt::Write for Rejecting {
            fn write_str(&mut self, text: &str) -> std::fmt::Result {
                if text.contains("last") {
                    return Err(std::fmt::Error);
                }
                self.output.push_str(text);
                Ok(())
            }
        }

        let options = Options::builder().start(1).end(2).build().unwrap();
        let mut sink = Rejecting {
            output: String::new(),
        };
        let mut window = LineWindow::new(&mut sink, &options);
        window.write_str("first\n").unwrap();
        assert!(window.write_str("last\n").is_err());
        assert!(!window.stopped());
        assert!(window.sink_failed());
    }

    #[test]
    fn an_intentional_stop_is_distinct_from_a_sink_failure() {
        let options = Options::builder().start(1).end(1).build().unwrap();
        let mut output = String::new();
        let mut window = LineWindow::new(&mut output, &options);
        assert!(window.write_str("last\n").is_err());
        assert!(window.stopped());
        assert!(!window.sink_failed());
        assert_eq!(output, "last\n");
    }
}
