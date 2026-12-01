//! Word for MS-DOS (`.doc`) documents and their Windows Write relatives.
//!
//! Word for MS-DOS and Windows Write share one flat file layout that is not
//! a compound file: a 128-byte header whose first word is `0xBE31` or
//! `0xBE32`, the document text from byte 128 on, and then whole 128-byte
//! pages of character and paragraph formatting, the footnote table, the
//! division (section) properties and table, and the summary sheet.
//! [`crate::write::Header::recognise`] recognises the layout by its header
//! structure, not by the first bytes alone.
//!
//! [`crate::Package`] opens a Word for MS-DOS document directly: the reader
//! parses the text, its character and paragraph formatting, its divisions,
//! running heads and footnotes, and presents them through the same
//! [`crate::Document`] model as a Word 97 document. Text is decoded with the
//! document's MS-DOS code page: 437 or 850 as its header names, and 850,
//! as LibreOffice reads them, for the earlier files whose header names none.
//!
//! The format is read-only. Everything the reader cannot carry into the
//! document model is listed, never dropped silently: each entry appears in
//! [`crate::Document::tolerance_report`] as a [`crate::Defect::Write`] entry
//! with its [`Defect`] class and the byte offset of the structure concerned.
//! Windows Write documents are recognised and refused.

mod codepage;
mod header;
mod lower;
mod pages;
mod properties;
mod tables;
#[cfg(test)]
mod tests;

pub use header::Header;
pub(crate) use header::VERSION_LEN;
pub(crate) use lower::{Lowered, lower};

/// The program family that wrote a flat Word for MS-DOS or Windows Write
/// file.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum Version {
    /// Microsoft Word for MS-DOS. Its header names the external style sheet
    /// (`.STY`) and printer driver the document was formatted with.
    WordForDos,
    /// Microsoft Windows Write, recognised by the nonzero page count it
    /// stores at header offset 0x60, where Word for MS-DOS stores zero.
    /// Such documents are not read.
    WindowsWrite,
}

impl Version {
    /// The program's name.
    #[must_use]
    pub const fn name(self) -> &'static str {
        match self {
            Self::WordForDos => "Word for DOS",
            Self::WindowsWrite => "Windows Write",
        }
    }
}

impl std::fmt::Display for Version {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter.write_str(self.name())
    }
}

/// The Word for MS-DOS formatting a [`Version::WordForDos`] document may
/// use that the document model does not carry.
///
/// The text the formatting applies to always stays in the document.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, PartialOrd, Ord)]
#[non_exhaustive]
pub enum Omission {
    /// Paragraphs or characters formatted with a style of the external style
    /// sheet the header names. The style sheet is a separate file, so such
    /// text keeps only its direct formatting.
    StyleSheet,
    /// Paragraph flag bits other than the alignment, and the paragraph
    /// border bytes, which are not read.
    ParagraphFlags,
    /// Character flag bits other than underline, hidden text and the
    /// special-character flag, which are not read.
    CharacterFlags,
    /// The division bytes other than the page size, margins, first page
    /// number, header and footer positions and columns: bytes 0 and 1 (the
    /// division break and page-number format), byte 16 and the bytes from
    /// 24 on, which are not read. Every division starts on a new page.
    DivisionFormat,
}

impl Omission {
    /// A short, stable description of what is not carried.
    #[must_use]
    pub const fn description(self) -> &'static str {
        match self {
            Self::StyleSheet => {
                "formatting from the external style sheet is not stored in the file"
            },
            Self::ParagraphFlags => {
                "paragraph flags other than alignment, and paragraph borders, are not read"
            },
            Self::CharacterFlags => {
                "character flags other than underline, hidden and special are not read"
            },
            Self::DivisionFormat => {
                "division break kinds, page-number formats and other division bytes are not read"
            },
        }
    }
}

/// The class of a Word for MS-DOS deviation the reader repaired, or of a
/// feature it omitted.
///
/// This enumeration is closed by design: it is the exhaustive contract of
/// what reading a Word for MS-DOS document may change. Every variant is
/// applied under every [`crate::Leniency`] variant and recorded as a
/// [`crate::Defect::Write`] entry; the recorded
/// [`crate::ToleratedDefect::context`] is the byte offset in the file of the
/// structure concerned.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum Defect {
    /// Formatting the document model does not carry; see [`Omission`].
    /// Recorded once per class, at the formatting page or division
    /// properties where it is first met.
    Omitted(Omission),
    /// A formatting page whose run count or property offset does not fit
    /// the page. The runs it describes read with default formatting.
    FormattedDiskPage,
    /// A formatting run that starts before the run before it ends, or ends
    /// before it starts. The overlapping part is read once, with the
    /// formatting of the earlier run.
    RunOrder,
    /// A footnote table whose entries are out of order or point outside the
    /// text, or with a reference the main text does not keep as one (it
    /// lies on a paragraph end or in a running head). The table reads as
    /// absent: there are no footnotes, and their text stays at the end of
    /// the main text.
    FootnoteTable,
    /// A division table whose entries are out of order or do not fit their
    /// pages. The document reads as one division with default properties.
    DivisionTable,
    /// Division properties stored outside the file. The division reads with
    /// default properties.
    DivisionProperties,
    /// A division whose text area is wider or taller than its page. The
    /// missing right or bottom margin reads as zero.
    PageGeometry,
    /// A header naming a code page other than 437 and 850. The text is
    /// decoded as code page 850, as for a header that names none.
    CodePage,
    /// A summary sheet whose string offsets do not fit its page, or whose
    /// layout is not the Word for MS-DOS one. The document reads without
    /// summary properties.
    Summary,
    /// A paragraph whose tab stops are out of order or repeated. They are
    /// sorted, as Word 97 requires, and a repeated position is kept once.
    /// Recorded once per document.
    TabStops,
    /// A character marked special that is neither a page number nor a
    /// footnote reference. It reads as the character its code page glyph
    /// shows.
    SpecialCharacter,
}

impl Defect {
    /// A short, stable description of what the repair did.
    #[must_use]
    pub const fn repair(self) -> &'static str {
        match self {
            Self::Omitted(omission) => omission.description(),
            Self::FormattedDiskPage => "read an unreadable formatting page as unformatted text",
            Self::RunOrder => "read overlapping formatting runs once, keeping the earlier run",
            Self::FootnoteTable => {
                "read an inconsistent footnote table as absent, keeping the footnote text as main text"
            },
            Self::DivisionTable => "read an inconsistent division table as one default division",
            Self::DivisionProperties => "read division properties outside the file as defaults",
            Self::PageGeometry => "read a text area larger than its page with zero margins",
            Self::CodePage => "decoded text of an unknown code page as code page 850",
            Self::Summary => "read an unreadable summary sheet as absent",
            Self::TabStops => "sorted the tab stops and dropped repeated positions",
            Self::SpecialCharacter => "read an unknown special character as its glyph",
        }
    }
}

/// The program family of the whole file `bytes`, recognised by its header
/// structure, or `None`; see [`Header::parse`].
#[must_use]
pub fn detect(bytes: &[u8]) -> Option<Version> {
    Header::parse(bytes).map(|header| header.version())
}
