//! Excel 5.0 and Excel 95 workbooks (BIFF5 and BIFF7).
//!
//! Excel 5.0 and Excel 95 store a workbook in the `Book` stream of a
//! compound file, with 8-bit text in the workbook's code page and no
//! shared-string table. [`crate::Package`] opens such a file directly and
//! reads it through the same model as an Excel 97-2003 workbook: the
//! worksheets with their cells (formula cells with their cached results),
//! number formats and dates, fonts and cell formats, merged cells, row
//! heights and column widths, notes, view, page and protection settings.
//! [`crate::Package::legacy_version`] returns
//! [`crate::records::BiffVersion::Biff5`] for it.
//!
//! The file is read-only: every edit, metadata change and re-serializing
//! export returns [`crate::Error::ReadOnly`], and an unedited save publishes
//! the original bytes. A file protected with XOR obfuscation (`FILEPASS`)
//! is refused with [`crate::Error::UnsupportedEncryption`].
//!
//! Notes keep their text and have no author
//! ([`crate::sheet_features::Note::author`] is `None`): the older `NOTE`
//! record has no author field. They are read through
//! [`crate::Package::sheet_features`].
//!
//! The decoded workbook is charged against
//! [`crate::SourceLimits::max_aggregate_bytes`] as it is read; a file whose
//! content exceeds it is refused with [`crate::Error::Limit`].
//!
//! What the reader does not carry into the model is never dropped
//! silently: each omission appears in the workbook's
//! [`crate::ToleranceReport`] as a [`crate::Defect::Biff5`] entry.

/// One class of Excel 5.0/95 content the reader repaired or did not read.
///
/// This enumeration is closed by design: it is the exhaustive contract of
/// what reading an Excel 5.0/95 workbook may leave out. Every variant is
/// applied under every [`crate::Leniency`] variant. Unless a variant says
/// otherwise, the recorded ordinal is the byte offset of the carrying record
/// in the `Book` stream and the observed value is one.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum Defect {
    /// Formula cells keep their cached results; the formulas are not read.
    /// Recorded once per worksheet, at its `BOF`, with the number of formula
    /// records.
    FormulaText,
    /// A formula announced a text result whose `STRING` record does not
    /// follow; the cell reads as empty text.
    MissingStringResult,
    /// Defined names (`NAME` records) are not read. Recorded once per
    /// substream, at the first `NAME`, with their number.
    DefinedNames,
    /// Embedded charts (nested `BOF`..`EOF` substreams) are not read.
    /// Recorded once per worksheet, at the first chart, with their number.
    EmbeddedChart,
    /// Drawing objects (`OBJ`, `TXO`, `IMDATA` and related records) are not
    /// read. Recorded once per worksheet, at the first such record, with
    /// their number.
    DrawingObjects,
    /// The character formatting runs of rich text (`RSTRING`) are not read;
    /// the text is. Recorded once per worksheet, at the first `RSTRING`,
    /// with their number.
    RichTextRuns,
    /// Text not valid in the file's code page was decoded with U+FFFD
    /// replacement characters.
    TextDecoding,
    /// The selection of a window pane other than the active one is not read.
    /// Recorded once per worksheet, at its `BOF`, with their number.
    CellSelection,
    /// A record this reader does not interpret is not read. Recorded once per
    /// substream and record type, at the first one; the observed value is
    /// the record type.
    OtherRecord,
    /// A cell record named a position a later record also names; the later
    /// record wins, as in Excel. The ordinal is the replaced record's offset.
    DuplicateCell,
    /// A record this reader interprets was malformed and is skipped. The
    /// observed value is the record type.
    MalformedRecord,
    /// Bytes follow the worksheet's `EOF` record; they are not read. The
    /// observed value is their number.
    TrailingData,
    /// Content beyond a limit of the workbook model (fonts, cell formats,
    /// number formats, text length) was shortened or left out, once per
    /// decision. The ordinal is the sheet's position (zero for the
    /// workbook).
    Biff8Limit,
    /// A chart sheet, macro sheet, dialog sheet or Visual Basic module is not
    /// read and not listed among the sheets. The ordinal is its
    /// `BOUNDSHEET` record; the observed value is the sheet type (zero for a
    /// dialog sheet, 1 macro, 2 chart, 6 module) or the `BOF` substream type.
    SheetContent,
    /// A `BOUNDSHEET` record points outside the stream or at a record other
    /// than a `BOF`; the sheet is not read. The ordinal is the `BOUNDSHEET`
    /// record.
    SheetPosition,
    /// A sheet name later Excel versions do not accept (a character of
    /// `: \ * ? / [ ]`, an edge apostrophe, an empty or a repeated name)
    /// was repaired: each such character became `_`, edge apostrophes were
    /// dropped, an empty name became `Sheet` and a repeated one gained a
    /// ` (n)` suffix. The ordinal is the sheet's `BOUNDSHEET` record.
    SheetName,
    /// The Visual Basic project stored beside the workbook is not read. The
    /// ordinal is zero.
    VbaProject,
}

impl Defect {
    /// A short, stable description of what was repaired or not read.
    #[must_use]
    pub const fn description(self) -> &'static str {
        match self {
            Self::FormulaText => {
                "formula text is not read; formula cells keep their cached results"
            },
            Self::MissingStringResult => "a formula's STRING result record is missing",
            Self::DefinedNames => "defined names are not read",
            Self::EmbeddedChart => "embedded charts are not read",
            Self::DrawingObjects => "drawing objects are not read",
            Self::RichTextRuns => "rich-text formatting runs are not read",
            Self::TextDecoding => {
                "text invalid in the code page was decoded with replacement characters"
            },
            Self::CellSelection => "the selection of an inactive pane is not read",
            Self::OtherRecord => "a record the reader does not interpret is not read",
            Self::DuplicateCell => "a later record replaced a cell at the same position",
            Self::MalformedRecord => "a malformed record was skipped",
            Self::TrailingData => "bytes after the last EOF record are not read",
            Self::Biff8Limit => "content beyond a workbook-model limit was shortened or left out",
            Self::SheetContent => "a chart, macro, dialog or module sheet is not read",
            Self::SheetPosition => "a BOUNDSHEET position does not point at a sheet",
            Self::SheetName => "a sheet name later Excel versions do not accept was repaired",
            Self::VbaProject => "the Visual Basic project is not read",
        }
    }
}

impl From<Defect> for crate::Defect {
    fn from(defect: Defect) -> Self {
        crate::Defect::Biff5(defect)
    }
}
