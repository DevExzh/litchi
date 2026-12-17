//! The word-processing family view, [`DocumentView`], and the elements it
//! returns: [`Paragraph`], [`Run`], [`Table`], [`Row`], [`Cell`],
//! [`CellMerge`] and [`DocumentElement`].

mod cell_merge;
mod element;
mod paragraph;
mod run;
mod table;

pub use cell_merge::CellMerge;
pub use element::DocumentElement;
pub use paragraph::Paragraph;
pub use run::Run;
pub use table::{Cell, Row, Table};

use litchi_core::FileFormat;
use litchi_core::{
    SequentialTextWriter, TextObjectKind, TextOutputError, TextOutputOptions, TextOutputReport,
};
use std::io::Write;

#[cfg(feature = "doc")]
use crate::format::doc::Doc;
#[cfg(feature = "docx")]
use crate::format::docx::{Docx, DocxOwner};
#[cfg(feature = "odt")]
use crate::format::odt::{Odt, OdtOwner};
#[cfg(feature = "rtf")]
use crate::format::rtf::Rtf;
use crate::{Code, Error, Result};

/// The word-processing view of a [`File`](crate::File): paragraphs, tables
/// and the ordered elements of DOC, DOCX, RTF, ODT (with OTH and ODM) and
/// Pages documents.
///
/// [`File::document`](crate::File::document) returns it. Reads keep each
/// format's behavior: DOCX and ODT select single paragraphs
/// through their owners, so a source-backed document reads only what it is
/// asked for and reports a source changed after open as
/// [`Code::IoError`]; DOC and RTF project all
/// paragraphs, as their readers do.
///
/// A Pages document's paragraphs are the lines of its sections' body text,
/// section by section, with the anchor characters of inline objects
/// removed: the same paragraphs `/body/p[N]` addresses. Its tables are the
/// body tables, read through the leaf's cell reader.
///
/// ```no_run
/// # fn main() -> litchi_ops::Result<()> {
/// let file = litchi_ops::open("report.docx")?;
/// let document = file.document()?;
/// println!("{} paragraphs", document.paragraph_count()?);
/// for element in document.elements()? {
///     if let Some(paragraph) = element.as_paragraph() {
///         println!("{}", paragraph.text()?);
///     }
/// }
/// # Ok(())
/// # }
/// ```
#[derive(Clone, Copy)]
pub struct DocumentView<'a>(Inner<'a>);

/// A lazy, fallible sequence of document paragraphs.
///
/// The paragraph catalog is read when the iterator is created. Each paragraph
/// is decoded when `next` advances, so callers can stop before later stories
/// are materialized.
pub struct ParagraphIter<'a> {
    inner: ParagraphIterInner<'a>,
}

enum ParagraphIterInner<'a> {
    #[cfg(feature = "doc")]
    Doc {
        owner: &'a Doc,
        paragraphs: Box<litchi_doc::Paragraphs<'a>>,
    },
    Indexed {
        view: DocumentView<'a>,
        next: usize,
        end: usize,
    },
}

impl Iterator for ParagraphIter<'_> {
    type Item = Result<Paragraph>;

    fn next(&mut self) -> Option<Self::Item> {
        match &mut self.inner {
            #[cfg(feature = "doc")]
            ParagraphIterInner::Doc { owner, paragraphs } => {
                if let Err(error) = owner.check_source() {
                    return Some(Err(error));
                }
                match paragraphs.next() {
                    Some(Ok(paragraph)) => {
                        if let Err(error) = owner.check_source() {
                            Some(Err(error))
                        } else {
                            Some(Ok(Paragraph::Doc(paragraph)))
                        }
                    },
                    Some(Err(error)) => Some(Err(Error::from(error))),
                    None => None,
                }
            },
            ParagraphIterInner::Indexed { view, next, end } => {
                if *next >= *end {
                    return None;
                }
                let index = *next;
                *next += 1;
                Some(view.paragraph(index).and_then(|paragraph| {
                    paragraph.ok_or_else(|| {
                        Error::new(Code::PathNotFound, "paragraph index is no longer available")
                    })
                }))
            },
        }
    }

    fn size_hint(&self) -> (usize, Option<usize>) {
        match &self.inner {
            #[cfg(feature = "doc")]
            ParagraphIterInner::Doc { .. } => (0, None),
            ParagraphIterInner::Indexed { next, end, .. } => {
                let remaining = end.saturating_sub(*next);
                (remaining, Some(remaining))
            },
        }
    }
}

/// A lazy, fallible sequence of tables for document formats with indexed
/// native table access.
pub struct TableIter<'a> {
    inner: TableIterInner<'a>,
    marker: std::marker::PhantomData<&'a ()>,
}

enum TableIterInner<'a> {
    #[cfg(any(feature = "doc", feature = "docx"))]
    Indexed {
        view: DocumentView<'a>,
        next: usize,
        end: usize,
    },
    #[allow(dead_code)]
    Owned { tables: Vec<Table>, next: usize },
    #[allow(dead_code)]
    Marker(std::marker::PhantomData<&'a ()>),
}

impl Iterator for TableIter<'_> {
    type Item = Result<Table>;

    fn next(&mut self) -> Option<Self::Item> {
        match &mut self.inner {
            #[cfg(any(feature = "doc", feature = "docx"))]
            TableIterInner::Indexed { view, next, end } => {
                if *next >= *end {
                    return None;
                }
                let index = *next;
                *next += 1;
                Some(view.table(index).and_then(|table| {
                    table.ok_or_else(|| {
                        Error::new(Code::PathNotFound, "table index is no longer available")
                    })
                }))
            },
            TableIterInner::Owned { tables, next } => {
                let table = tables.get(*next)?.clone();
                *next += 1;
                Some(Ok(table))
            },
            TableIterInner::Marker(_) => None,
        }
    }

    fn size_hint(&self) -> (usize, Option<usize>) {
        let remaining = match &self.inner {
            #[cfg(any(feature = "doc", feature = "docx"))]
            TableIterInner::Indexed { next, end, .. } => end.saturating_sub(*next),
            TableIterInner::Owned { tables, next } => tables.len().saturating_sub(*next),
            TableIterInner::Marker(_) => 0,
        };
        (remaining, Some(remaining))
    }
}

impl ExactSizeIterator for TableIter<'_> {}

/// The handle a [`DocumentView`] reads, for the crate's adapters built on
/// the view.
#[derive(Clone, Copy)]
pub(crate) enum Inner<'a> {
    #[cfg(feature = "docx")]
    Docx(&'a Docx),
    #[cfg(feature = "doc")]
    Doc(&'a Doc),
    #[cfg(feature = "rtf")]
    Rtf(&'a Rtf),
    #[cfg(feature = "odt")]
    Odt(&'a Odt),
    #[cfg(feature = "pages")]
    Pages {
        /// The unified handle: its paragraph cache, and Markdown output.
        handle: &'a crate::format::iwork::Iwork,
        package: &'a litchi_pages::Package,
    },
}

/// Type a Pages leaf failure.
#[cfg(feature = "pages")]
fn pages_error(error: crate::format::iwork::LeafError) -> Error {
    crate::format::iwork::leaf_error(error, FileFormat::Pages)
}

/// The visible text of every Pages body paragraph, section by section,
/// built once per handle.
#[cfg(feature = "pages")]
fn pages_paragraphs<'a>(
    handle: &'a crate::format::iwork::Iwork,
    package: &litchi_pages::Package,
) -> Result<&'a [String]> {
    use crate::format::iwork::pages::{body_is_enabled, section_text, visible};

    if !body_is_enabled(package)? {
        return Ok(&[]);
    }
    Ok(handle.paragraph_texts(|| {
        let mut paragraphs = Vec::new();
        for index in 0..package.sections().len() {
            let text = section_text(package, index);
            paragraphs.extend(
                text.split(litchi_pages::section::paragraphs::is_break)
                    .map(|line| visible(line).0),
            );
        }
        paragraphs.into_boxed_slice()
    }))
}

/// Every Pages body table with its values, in catalog order: the tables
/// `/body/tbl[N]` addresses.
#[cfg(feature = "pages")]
fn pages_tables(package: &litchi_pages::Package) -> Result<Vec<Table>> {
    use crate::format::iwork::LeafError;

    if !crate::format::iwork::pages::body_is_enabled(package)? {
        return Ok(Vec::new());
    }
    // The leaf returns an empty catalog for a valid body-less or tableless
    // root. Every catalog error describes malformed rooted content or a
    // caller-selected resource failure and must reach the family view.
    let catalog = package
        .body_tables()
        .map_err(|error| pages_error(LeafError::PagesTableCatalog(error)))?;
    (0..catalog.len())
        .map(|index| {
            package
                .body_table_cells(litchi_pages::BodyTableSelector::index(index))
                .map(|table| Table::Pages(Box::new(table)))
                .map_err(|error| pages_error(LeafError::PagesTableCells(error)))
        })
        .collect()
}

/// Type an ODT element read: the ODT leaf reports `litchi_core::Error`.
#[cfg(feature = "odt")]
fn odt_error(error: litchi_core::Error) -> Error {
    Error::from(error).with_format(FileFormat::Odt)
}

/// Type an allocation failure of a projected collection.
#[cfg(any(feature = "docx", feature = "odt"))]
fn reserve<T>(capacity: usize, resource: &'static str, format: FileFormat) -> Result<Vec<T>> {
    let mut projected = Vec::new();
    projected.try_reserve_exact(capacity).map_err(|source| {
        Error::from(litchi_core::Error::Allocation { resource, source }).with_format(format)
    })?;
    Ok(projected)
}

/// Whether an opaque DOCX body child carries no body content.
///
/// Section properties affect pagination, not the linear body stream, and a
/// body-level `bookmarkStart` or `bookmarkEnd` (ECMA-376 Part 1, 17.13.6.2
/// and 17.13.6.1) only marks a position between blocks; the document's
/// bookmarks still report it. Both appear as opaque body children in DOCX's
/// ordered-block view and must not make an otherwise textual document
/// unreadable.
#[cfg(feature = "docx")]
pub(crate) fn docx_unknown_carries_no_content(block: &litchi_docx::OpaqueBlock) -> bool {
    let bytes = block.xml_bytes();
    let Some(open) = bytes.iter().position(|byte| *byte == b'<') else {
        return false;
    };
    let name_start = open.saturating_add(1);
    let Some(name_end) = bytes[name_start..]
        .iter()
        .position(|byte| matches!(*byte, b' ' | b'\t' | b'\r' | b'\n' | b'/' | b'>'))
        .map(|offset| name_start.saturating_add(offset))
    else {
        return false;
    };
    let name = &bytes[name_start..name_end];
    let local = name.strip_prefix(b"w:").unwrap_or(name);
    matches!(local, b"sectPr" | b"bookmarkStart" | b"bookmarkEnd")
}

/// Project DOCX ordered elements; an active unmodeled body block is refused
/// rather than silently dropped.
#[cfg(feature = "docx")]
fn docx_elements(raw: Vec<litchi_docx::Element>) -> Result<Vec<DocumentElement>> {
    let mut elements = reserve(
        raw.len(),
        "unified DOCX document elements",
        FileFormat::Docx,
    )?;
    for element in raw {
        if let Some(projected) = docx_element(element)? {
            elements.push(projected);
        }
    }
    Ok(elements)
}

#[cfg(feature = "docx")]
pub(crate) fn docx_element(element: litchi_docx::Element) -> Result<Option<DocumentElement>> {
    Ok(match element {
        litchi_docx::Element::Paragraph(paragraph) => Some(DocumentElement::Paragraph(Box::new(
            Paragraph::Docx(*paragraph),
        ))),
        litchi_docx::Element::Table(table) => {
            Some(DocumentElement::Table(Box::new(Table::Docx(table))))
        },
        litchi_docx::Element::Unknown(block) => {
            if !docx_unknown_carries_no_content(&block) {
                return Err(Error::new(
                    Code::UnsupportedElement,
                    "the document view cannot represent an active unmodeled DOCX body block",
                )
                .with_format(FileFormat::Docx));
            }
            None
        },
    })
}

/// Detach RTF paragraphs from the source buffer.
#[cfg(feature = "rtf")]
fn owned_rtf_paragraph(
    paragraph: litchi_rtf::ParagraphContent<'_>,
) -> litchi_rtf::ParagraphContent<'static> {
    litchi_rtf::ParagraphContent::new(
        paragraph.properties,
        paragraph
            .runs
            .into_iter()
            .map(|run| {
                litchi_rtf::Run::new(
                    std::borrow::Cow::Owned(run.text.into_owned()),
                    run.formatting,
                )
            })
            .collect(),
    )
}

impl<'a> DocumentView<'a> {
    #[cfg(feature = "docx")]
    pub(crate) fn docx(handle: &'a Docx) -> Self {
        Self(Inner::Docx(handle))
    }

    #[cfg(feature = "doc")]
    pub(crate) fn doc(handle: &'a Doc) -> Self {
        Self(Inner::Doc(handle))
    }

    #[cfg(feature = "rtf")]
    pub(crate) fn rtf(handle: &'a Rtf) -> Self {
        Self(Inner::Rtf(handle))
    }

    #[cfg(feature = "odt")]
    pub(crate) fn odt(handle: &'a Odt) -> Self {
        Self(Inner::Odt(handle))
    }

    #[cfg(feature = "pages")]
    pub(crate) fn pages(
        handle: &'a crate::format::iwork::Iwork,
        package: &'a litchi_pages::Package,
    ) -> Self {
        Self(Inner::Pages { handle, package })
    }

    /// The handle this view reads.
    #[cfg_attr(
        not(feature = "markdown"),
        expect(dead_code, reason = "the Markdown adapter is the only reader")
    )]
    pub(crate) fn inner(&self) -> Inner<'a> {
        self.0
    }

    /// The format of the document.
    #[must_use]
    pub fn format(&self) -> FileFormat {
        match self.0 {
            #[cfg(feature = "docx")]
            Inner::Docx(_) => FileFormat::Docx,
            #[cfg(feature = "doc")]
            Inner::Doc(_) => FileFormat::Doc,
            #[cfg(feature = "rtf")]
            Inner::Rtf(_) => FileFormat::Rtf,
            #[cfg(feature = "odt")]
            Inner::Odt(odt) => odt.format(),
            #[cfg(feature = "pages")]
            Inner::Pages { .. } => FileFormat::Pages,
        }
    }

    /// The number of paragraphs.
    ///
    /// # Errors
    ///
    /// Returns [`Code::IoError`] when a source-backed
    /// document changed after open, and the format's typed error when its
    /// body cannot be parsed.
    pub fn paragraph_count(&self) -> Result<usize> {
        match self.0 {
            #[cfg(feature = "docx")]
            Inner::Docx(docx) => match docx.owner() {
                DocxOwner::Eager(package) => Ok(package.document()?.paragraph_count()?),
                owner @ DocxOwner::Source(package) => owner.finish(
                    package
                        .document()
                        .and_then(|document| document.paragraph_count())
                        .map_err(Error::from),
                ),
            },
            #[cfg(feature = "doc")]
            Inner::Doc(doc) => {
                let result = (|| Ok(doc.reader()?.paragraph_count()?))();
                doc.check_source()?;
                result
            },
            #[cfg(feature = "rtf")]
            Inner::Rtf(rtf) => Ok(rtf.document().paragraph_count()),
            #[cfg(feature = "odt")]
            Inner::Odt(odt) => odt.paragraph_count(),
            #[cfg(feature = "pages")]
            Inner::Pages { handle, package } => Ok(pages_paragraphs(handle, package)?.len()),
        }
    }

    /// The visible text of the paragraph at zero-based `index`, or `None`
    /// past the last paragraph.
    ///
    /// DOCX and ODT select the paragraph through their owners; DOC and RTF
    /// use the same projection as [`Self::paragraphs`].
    ///
    /// # Errors
    ///
    /// As [`Self::paragraph_count`].
    pub fn paragraph_text(
        &self,
        index: impl Into<litchi_core::Position>,
    ) -> Result<Option<String>> {
        let index = index.into().get();
        match self.0 {
            #[cfg(feature = "docx")]
            Inner::Docx(docx) => match docx.owner() {
                DocxOwner::Eager(package) => package
                    .document()?
                    .paragraph(index)?
                    .map(|paragraph| Ok(paragraph.text()?))
                    .transpose(),
                owner @ DocxOwner::Source(package) => owner.finish(
                    package
                        .document()
                        .and_then(|document| document.paragraph_text(index))
                        .map_err(Error::from),
                ),
            },
            #[cfg(feature = "doc")]
            Inner::Doc(doc) => {
                let result = (|| {
                    doc.reader()?
                        .paragraphs()?
                        .into_iter()
                        .nth(index)
                        .map(|paragraph| Ok(paragraph.text()?.to_owned()))
                        .transpose()
                })();
                doc.check_source()?;
                result
            },
            #[cfg(feature = "rtf")]
            Inner::Rtf(rtf) => Ok(rtf
                .document()
                .paragraphs_with_content()
                .into_iter()
                .nth(index)
                .map(|paragraph| paragraph.text())),
            #[cfg(feature = "odt")]
            Inner::Odt(odt) => match odt.owner() {
                OdtOwner::Eager(document) => document
                    .paragraph(index)
                    .map_err(odt_error)?
                    .map(|paragraph| paragraph.text().map_err(odt_error))
                    .transpose(),
                #[cfg(any(unix, windows))]
                owner @ OdtOwner::Source(document) => {
                    owner.finish(document.paragraph(index).and_then(|paragraph| {
                        paragraph.map(|paragraph| paragraph.text()).transpose()
                    }))
                },
            },
            #[cfg(feature = "pages")]
            Inner::Pages { handle, package } => {
                Ok(pages_paragraphs(handle, package)?.get(index).cloned())
            },
        }
    }

    /// The paragraph at zero-based `index`, or `None` past the last
    /// paragraph.
    ///
    /// # Errors
    ///
    /// As [`Self::paragraph_count`].
    pub fn paragraph(&self, index: impl Into<litchi_core::Position>) -> Result<Option<Paragraph>> {
        let index = index.into().get();
        match self.0 {
            #[cfg(feature = "docx")]
            Inner::Docx(docx) => match docx.owner() {
                DocxOwner::Eager(package) => {
                    Ok(package.document()?.paragraph(index)?.map(Paragraph::Docx))
                },
                owner @ DocxOwner::Source(package) => owner.finish(
                    package
                        .document()
                        .and_then(|document| document.paragraph(index))
                        .map(|paragraph| paragraph.map(Paragraph::Docx))
                        .map_err(Error::from),
                ),
            },
            #[cfg(feature = "doc")]
            Inner::Doc(doc) => {
                let result = (|| {
                    Ok(doc
                        .reader()?
                        .paragraphs()?
                        .into_iter()
                        .nth(index)
                        .map(Paragraph::Doc))
                })();
                doc.check_source()?;
                result
            },
            #[cfg(feature = "rtf")]
            Inner::Rtf(_) => Ok(self.paragraphs()?.into_iter().nth(index)),
            #[cfg(feature = "odt")]
            Inner::Odt(odt) => match odt.owner() {
                OdtOwner::Eager(document) => Ok(document
                    .paragraph(index)
                    .map_err(odt_error)?
                    .map(Paragraph::Odt)),
                #[cfg(any(unix, windows))]
                owner @ OdtOwner::Source(document) => owner.finish(
                    document
                        .paragraph(index)
                        .map(|paragraph| paragraph.map(Paragraph::Odt)),
                ),
            },
            #[cfg(feature = "pages")]
            Inner::Pages { handle, package } => Ok(pages_paragraphs(handle, package)?
                .get(index)
                .cloned()
                .map(Paragraph::Pages)),
        }
    }

    /// Lazily read every paragraph in document order.
    ///
    /// The returned iterator yields one typed error at the paragraph that
    /// fails, while preserving already decoded paragraphs for the caller.
    #[allow(irrefutable_let_patterns)]
    pub fn paragraphs_iter(&self) -> Result<ParagraphIter<'a>> {
        #[cfg(feature = "doc")]
        if let Inner::Doc(doc) = self.0 {
            let paragraphs = doc.reader()?.paragraphs_iter();
            return Ok(ParagraphIter {
                inner: ParagraphIterInner::Doc {
                    owner: doc,
                    paragraphs: Box::new(paragraphs),
                },
            });
        }
        let end = self.paragraph_count()?;
        Ok(ParagraphIter {
            inner: ParagraphIterInner::Indexed {
                view: *self,
                next: 0,
                end,
            },
        })
    }

    /// Stream paragraph text to a caller-owned sink with bounded output.
    #[allow(unreachable_code)]
    pub fn write_text_to<W: Write + ?Sized>(
        &self,
        output: &mut W,
        options: TextOutputOptions<'_>,
    ) -> std::result::Result<TextOutputReport, TextOutputError<Error>> {
        match self.0 {
            #[cfg(feature = "docx")]
            Inner::Docx(docx) => return docx.write_text_to(output, options),
            #[cfg(feature = "odt")]
            Inner::Odt(odt) => return odt.write_text_to(output, options),
            #[cfg(feature = "rtf")]
            Inner::Rtf(rtf) => return rtf.write_text_to(output, options),
            #[cfg(feature = "doc")]
            Inner::Doc(doc) => {
                // The legacy DOC text API uses carriage returns as paragraph
                // marks. Keep that historical wire text while decoding one
                // paragraph at a time through the leaf reader.
                let mut writer =
                    SequentialTextWriter::new(output, options.with_paragraph_separator("\r"));
                let reader = doc.reader().map_err(|error| writer.document_error(error))?;
                for paragraph in reader.paragraphs_iter() {
                    let paragraph =
                        paragraph.map_err(|error| writer.document_error(Error::from(error)))?;
                    let text = paragraph
                        .text()
                        .map_err(|error| writer.document_error(Error::from(error)))?;
                    writer.write_object(
                        TextObjectKind::Paragraph,
                        &litchi_doc::parts::text::plain_text_breaks(text),
                    )?;
                }
                doc.check_source()
                    .map_err(|error| writer.document_error(error))?;
                return Ok(writer.finish());
            },
            #[cfg(feature = "pages")]
            Inner::Pages { package, .. } => {
                let mut writer = SequentialTextWriter::new(output, options);
                let sections = crate::format::iwork::plain::page_sections(package)
                    .map_err(|error| writer.document_error(error.with_format(FileFormat::Pages)))?;
                for section in sections {
                    let text = section.map_err(|error| {
                        writer.document_error(error.with_format(FileFormat::Pages))
                    })?;
                    writer.write_object(TextObjectKind::Paragraph, &text)?;
                }
                return Ok(writer.finish());
            },
        }
        #[allow(unreachable_code)]
        let mut writer = SequentialTextWriter::new(output, options);
        let paragraphs = self
            .paragraphs_iter()
            .map_err(|error| writer.document_error(error))?;
        for paragraph in paragraphs {
            let paragraph = paragraph.map_err(|error| writer.document_error(error))?;
            let text = paragraph
                .text()
                .map_err(|error| writer.document_error(error))?;
            writer.write_object(TextObjectKind::Paragraph, &text)?;
        }
        Ok(writer.finish())
    }

    #[cfg(any(feature = "doc", feature = "docx"))]
    fn table_count(&self) -> Result<usize> {
        match self.0 {
            #[cfg(feature = "docx")]
            Inner::Docx(docx) => match docx.owner() {
                DocxOwner::Eager(package) => Ok(package.document()?.table_count()?),
                owner @ DocxOwner::Source(package) => owner.finish(
                    package
                        .document()
                        .and_then(|document| document.table_count())
                        .map_err(Error::from),
                ),
            },
            #[cfg(feature = "doc")]
            Inner::Doc(doc) => {
                let result = doc.reader()?.table_count();
                doc.check_source()?;
                result.map_err(Error::from)
            },
            #[cfg(any(feature = "rtf", feature = "odt", feature = "pages"))]
            _ => Err(Error::new(
                Code::UnsupportedCapability,
                "this document format does not expose indexed native table reads",
            )),
        }
    }

    #[cfg(any(feature = "doc", feature = "docx"))]
    fn table(&self, index: usize) -> Result<Option<Table>> {
        match self.0 {
            #[cfg(feature = "docx")]
            Inner::Docx(docx) => match docx.owner() {
                DocxOwner::Eager(package) => Ok(package
                    .document()?
                    .table(index)?
                    .map(|table| Table::Docx(Box::new(table)))),
                owner @ DocxOwner::Source(package) => owner.finish(
                    package
                        .document()
                        .and_then(|document| document.table(index))
                        .map(|table| table.map(|table| Table::Docx(Box::new(table))))
                        .map_err(Error::from),
                ),
            },
            #[cfg(feature = "doc")]
            Inner::Doc(doc) => {
                let result = doc
                    .reader()?
                    .body_table(litchi_core::Position::new(index))
                    .map(|table| table.map(|table| Table::Doc(Box::new(table))));
                doc.check_source()?;
                result.map_err(Error::from)
            },
            #[cfg(any(feature = "rtf", feature = "odt", feature = "pages"))]
            _ => Err(Error::new(
                Code::UnsupportedCapability,
                "this document format does not expose indexed native table reads",
            )),
        }
    }

    /// Lazily read tables in document order. Indexed DOC and DOCX readers
    /// decode one table per item. ODT, RTF and Pages retain one detached table
    /// catalog because those leaves do not expose an indexed table cursor.
    pub fn tables_iter(&self) -> Result<TableIter<'a>> {
        match self.0 {
            #[cfg(feature = "doc")]
            Inner::Doc(_) => {
                let end = self.table_count()?;
                Ok(TableIter {
                    inner: TableIterInner::Indexed {
                        view: *self,
                        next: 0,
                        end,
                    },
                    marker: std::marker::PhantomData,
                })
            },
            #[cfg(feature = "docx")]
            Inner::Docx(_) => {
                let end = self.table_count()?;
                Ok(TableIter {
                    inner: TableIterInner::Indexed {
                        view: *self,
                        next: 0,
                        end,
                    },
                    marker: std::marker::PhantomData,
                })
            },
            #[cfg(any(feature = "rtf", feature = "odt", feature = "pages"))]
            _ => Ok(TableIter {
                inner: TableIterInner::Owned {
                    tables: self.tables()?,
                    next: 0,
                },
                marker: std::marker::PhantomData,
            }),
        }
    }

    /// Every paragraph, in document order.
    ///
    /// # Errors
    ///
    /// As [`Self::paragraph_count`].
    pub fn paragraphs(&self) -> Result<Vec<Paragraph>> {
        match self.0 {
            #[cfg(feature = "docx")]
            Inner::Docx(docx) => match docx.owner() {
                DocxOwner::Eager(package) => Ok(package
                    .document()?
                    .paragraphs()?
                    .into_iter()
                    .map(Paragraph::Docx)
                    .collect()),
                owner @ DocxOwner::Source(package) => owner.finish((|| {
                    let paragraphs = package.document()?.paragraphs()?;
                    let mut projected = reserve(
                        paragraphs.len(),
                        "unified source-backed DOCX paragraphs",
                        FileFormat::Docx,
                    )?;
                    projected.extend(paragraphs.into_iter().map(Paragraph::Docx));
                    Ok(projected)
                })()),
            },
            #[cfg(feature = "doc")]
            Inner::Doc(doc) => {
                let result = (|| {
                    Ok(doc
                        .reader()?
                        .paragraphs()?
                        .into_iter()
                        .map(Paragraph::Doc)
                        .collect())
                })();
                doc.check_source()?;
                result
            },
            #[cfg(feature = "rtf")]
            Inner::Rtf(rtf) => Ok(rtf
                .document()
                .paragraphs_with_content()
                .into_iter()
                .map(|paragraph| Paragraph::Rtf(owned_rtf_paragraph(paragraph)))
                .collect()),
            #[cfg(feature = "odt")]
            Inner::Odt(odt) => match odt.owner() {
                OdtOwner::Eager(document) => Ok(document
                    .paragraphs()
                    .map_err(odt_error)?
                    .into_iter()
                    .map(Paragraph::Odt)
                    .collect()),
                #[cfg(any(unix, windows))]
                owner @ OdtOwner::Source(document) => {
                    let paragraphs = owner.finish(document.paragraphs())?;
                    let mut projected = reserve(
                        paragraphs.len(),
                        "unified source-backed ODT paragraphs",
                        FileFormat::Odt,
                    )?;
                    projected.extend(paragraphs.into_iter().map(Paragraph::Odt));
                    Ok(projected)
                },
            },
            #[cfg(feature = "pages")]
            Inner::Pages { handle, package } => Ok(pages_paragraphs(handle, package)?
                .iter()
                .cloned()
                .map(Paragraph::Pages)
                .collect()),
        }
    }

    /// Every table, in document order.
    ///
    /// # Errors
    ///
    /// As [`Self::paragraph_count`].
    pub fn tables(&self) -> Result<Vec<Table>> {
        match self.0 {
            #[cfg(feature = "docx")]
            Inner::Docx(docx) => match docx.owner() {
                DocxOwner::Eager(package) => Ok(package
                    .document()?
                    .tables()?
                    .into_iter()
                    .map(|table| Table::Docx(Box::new(table)))
                    .collect()),
                owner @ DocxOwner::Source(package) => owner.finish((|| {
                    let tables = package.document()?.tables()?;
                    let mut projected = reserve(
                        tables.len(),
                        "unified source-backed DOCX tables",
                        FileFormat::Docx,
                    )?;
                    projected.extend(tables.into_iter().map(|table| Table::Docx(Box::new(table))));
                    Ok(projected)
                })()),
            },
            #[cfg(feature = "doc")]
            Inner::Doc(doc) => {
                let result = (|| {
                    Ok(doc
                        .reader()?
                        .tables()?
                        .into_iter()
                        .map(|table| Table::Doc(Box::new(table)))
                        .collect())
                })();
                doc.check_source()?;
                result
            },
            // Detach each table from the source buffer without flattening it:
            // `into_owned` keeps merge roles, borders, widths, nested tables
            // and drawings that a text-only rebuild would discard.
            #[cfg(feature = "rtf")]
            Inner::Rtf(rtf) => Ok(rtf
                .document()
                .tables()
                .iter()
                .map(|table| Table::Rtf(Box::new(table.clone().into_owned())))
                .collect()),
            #[cfg(feature = "odt")]
            Inner::Odt(odt) => match odt.owner() {
                OdtOwner::Eager(document) => Ok(document
                    .tables()
                    .map_err(odt_error)?
                    .into_iter()
                    .map(|table| Table::Odt(Box::new(table)))
                    .collect()),
                #[cfg(any(unix, windows))]
                owner @ OdtOwner::Source(document) => {
                    let tables = owner.finish(document.tables())?;
                    let mut projected = reserve(
                        tables.len(),
                        "unified source-backed ODT tables",
                        FileFormat::Odt,
                    )?;
                    projected.extend(tables.into_iter().map(|table| Table::Odt(Box::new(table))));
                    Ok(projected)
                },
            },
            #[cfg(feature = "pages")]
            Inner::Pages { package, .. } => pages_tables(package),
        }
    }

    /// Every paragraph and table for sequential processing such as Markdown
    /// conversion. DOC, DOCX and ODT retain document order; RTF exposes its
    /// separate catalogs as paragraphs followed by tables (the `table-order`
    /// capability gap), and so does Pages, whose body tables are anchored
    /// objects the paragraph text does not place.
    ///
    /// DOCX section properties are skipped; any other unmodeled DOCX body
    /// block is refused rather than dropped. ODT headings become paragraphs;
    /// ODT lists are skipped, as the facade skipped them.
    ///
    /// # Errors
    ///
    /// Returns [`Code::UnsupportedElement`]
    /// for an active unmodeled DOCX body block, and otherwise as
    /// [`Self::paragraph_count`].
    pub fn elements(&self) -> Result<Vec<DocumentElement>> {
        match self.0 {
            #[cfg(feature = "docx")]
            Inner::Docx(docx) => match docx.owner() {
                DocxOwner::Eager(package) => docx_elements(package.document()?.elements()?),
                owner @ DocxOwner::Source(package) => {
                    owner.finish((|| docx_elements(package.document()?.elements()?))())
                },
            },
            #[cfg(feature = "doc")]
            Inner::Doc(doc) => {
                let result = (|| {
                    Ok(doc
                        .reader()?
                        .elements()?
                        .into_iter()
                        .map(|element| match element {
                            litchi_doc::Element::Paragraph(paragraph) => {
                                DocumentElement::Paragraph(Box::new(Paragraph::Doc(*paragraph)))
                            },
                            litchi_doc::Element::Table(table) => {
                                DocumentElement::Table(Box::new(Table::Doc(table)))
                            },
                        })
                        .collect())
                })();
                doc.check_source()?;
                result
            },
            #[cfg(feature = "rtf")]
            Inner::Rtf(rtf) => Ok(rtf
                .document()
                .iter_elements()
                .map(|element| match element {
                    litchi_rtf::DocumentElement::Paragraph(paragraph) => {
                        DocumentElement::Paragraph(Box::new(Paragraph::Rtf(owned_rtf_paragraph(
                            paragraph,
                        ))))
                    },
                    // Detach without flattening; see `tables`.
                    litchi_rtf::DocumentElement::Table(table) => {
                        DocumentElement::Table(Box::new(Table::Rtf(Box::new(table.into_owned()))))
                    },
                })
                .collect()),
            #[cfg(feature = "odt")]
            Inner::Odt(odt) => odt_elements(odt),
            #[cfg(feature = "pages")]
            Inner::Pages { handle, package } => {
                let tables = pages_tables(package)?;
                Ok(pages_paragraphs(handle, package)?
                    .iter()
                    .cloned()
                    .map(|paragraph| {
                        DocumentElement::Paragraph(Box::new(Paragraph::Pages(paragraph)))
                    })
                    .chain(
                        tables
                            .into_iter()
                            .map(|table| DocumentElement::Table(Box::new(table))),
                    )
                    .collect())
            },
        }
    }
}

/// Project ODT ordered elements as the facade did for each owner.
#[cfg(feature = "odt")]
fn odt_elements(odt: &Odt) -> Result<Vec<DocumentElement>> {
    use litchi_odt::elements::parser::OrderElement;
    use litchi_odt::elements::text::Paragraph as ElementParagraph;

    match odt.owner() {
        OdtOwner::Eager(document) => {
            let mut elements = Vec::new();
            for element in document.elements().map_err(odt_error)? {
                match element {
                    OrderElement::Paragraph(paragraph) => {
                        elements.push(DocumentElement::Paragraph(Box::new(Paragraph::Odt(
                            paragraph,
                        ))));
                    },
                    OrderElement::NumberedParagraph(paragraph) => {
                        elements.push(DocumentElement::Paragraph(Box::new(Paragraph::Odt(
                            paragraph.into_paragraph(),
                        ))));
                    },
                    OrderElement::Heading(heading) => {
                        // A heading becomes a paragraph with its text and
                        // style; an unreadable heading is skipped, as the
                        // facade skipped it.
                        if let Ok(text) = heading.text() {
                            let mut paragraph = ElementParagraph::new();
                            paragraph.set_text(&text);
                            if let Some(style) = heading.style_name() {
                                paragraph.set_style_name(style);
                            }
                            elements.push(DocumentElement::Paragraph(Box::new(Paragraph::Odt(
                                paragraph,
                            ))));
                        }
                    },
                    OrderElement::Table(table) => {
                        elements.push(DocumentElement::Table(Box::new(Table::Odt(Box::new(
                            table,
                        )))));
                    },
                    OrderElement::List(_) => {},
                }
            }
            Ok(elements)
        },
        #[cfg(any(unix, windows))]
        owner @ OdtOwner::Source(document) => owner.finish((|| {
            let raw = document.elements()?;
            let mut elements = Vec::new();
            elements.try_reserve_exact(raw.len()).map_err(|source| {
                litchi_core::Error::Allocation {
                    resource: "unified source-backed ODT document elements",
                    source,
                }
            })?;
            for element in raw {
                match element {
                    OrderElement::Paragraph(paragraph) => {
                        elements.push(DocumentElement::Paragraph(Box::new(Paragraph::Odt(
                            paragraph,
                        ))));
                    },
                    OrderElement::NumberedParagraph(paragraph) => {
                        elements.push(DocumentElement::Paragraph(Box::new(Paragraph::Odt(
                            paragraph.into_paragraph(),
                        ))));
                    },
                    OrderElement::Heading(heading) => {
                        elements.push(DocumentElement::Paragraph(Box::new(Paragraph::Odt(
                            heading.try_into_paragraph()?,
                        ))));
                    },
                    OrderElement::Table(table) => {
                        elements.push(DocumentElement::Table(Box::new(Table::Odt(Box::new(
                            table,
                        )))));
                    },
                    OrderElement::List(_) => {},
                }
            }
            Ok(elements)
        })()),
    }
}

impl std::fmt::Debug for DocumentView<'_> {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter
            .debug_struct("DocumentView")
            .field("format", &self.format())
            .finish_non_exhaustive()
    }
}
