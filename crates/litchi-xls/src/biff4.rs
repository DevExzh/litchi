//! Excel 4.0 worksheets (BIFF4).
//!
//! Excel 4.0 stores a worksheet as a bare BIFF4 record stream, without a
//! compound file, with 8-bit text in the file's code page and the fonts,
//! number formats and cell formats inline. [`crate::Package`] opens such a
//! file directly and reads it as a workbook of one worksheet named
//! `Sheet1`, through the same model as an Excel 97-2003 workbook: cells
//! (formula cells with their cached results), number formats and dates,
//! fonts and cell formats, row heights and column widths, notes, view, page
//! and protection settings. [`crate::Package::legacy_version`] returns
//! [`crate::records::BiffVersion::Biff4`] for it.
//!
//! The file is read-only: every edit, metadata change and re-serializing
//! export returns [`crate::Error::ReadOnly`], and an unedited save publishes
//! the original bytes. A file protected with XOR obfuscation (`FILEPASS`)
//! is refused with [`crate::Error::UnsupportedEncryption`]. Excel 4.0
//! workbooks, chart and macro sheets, and Excel 2.x and 3.0 files, are
//! refused with [`crate::Error::UnsupportedBiffVersion`].
//!
//! Notes keep their text and have no author
//! ([`crate::sheet_features::Note::author`] is `None`): the older `NOTE`
//! record has no author field. They are read through
//! [`crate::Package::sheet_features`].
//!
//! The decoded worksheet is charged against
//! [`crate::SourceLimits::max_aggregate_bytes`] as it is read; a file whose
//! content exceeds it is refused with [`crate::Error::Limit`].
//!
//! What the reader does not carry into the model is never dropped
//! silently: each omission appears in the workbook's
//! [`crate::ToleranceReport`] as a [`crate::Defect::Biff4`] entry.
//! Those entries name records of the original file. The report can also hold
//! repairs of other classes, made while the internal Excel 97-2003 copy the
//! reader translates the file into was read; such an entry cannot be located
//! in the original file, so its ordinal and observed value are zero.

/// Whether `bytes` begin with the `BOF` record of a file Excel 2.x, 3.0 or
/// 4.0 wrote: a bare BIFF record stream without a compound file. The `BOF`
/// payload and a plausible next record header must be within `bytes`; the
/// first 24 bytes of a file are enough to decide.
///
/// [`crate::Package`] reads the Excel 4.0 worksheets among them and refuses
/// the rest with [`crate::Error::UnsupportedBiffVersion`].
#[must_use]
pub fn is_bare_stream(bytes: &[u8]) -> bool {
    crate::legacy::classify_bare_stream(bytes).is_some()
}

/// One class of Excel 4.0 content the reader repaired or did not read.
///
/// This enumeration is closed by design: it is the exhaustive contract of
/// what reading an Excel 4.0 worksheet may leave out. Every variant is
/// applied under every [`crate::Leniency`] variant. Unless a variant says
/// otherwise, the recorded ordinal is the byte offset of the carrying record
/// in the file and the observed value is one.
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
    /// A `NUMBER`, `RK`, `MULRK` or `FORMULA` value is not a finite number
    /// (an infinity or a NaN); the cell reads as blank and keeps its format,
    /// as LibreOffice reads it. The observed value is the cell's row.
    NonFiniteNumber,
    /// A `NUMBER`, `RK`, `MULRK` or `FORMULA` value is a subnormal number or
    /// negative zero, which later Excel versions do not store; it reads as
    /// zero. The observed value is the cell's row.
    SubnormalNumber,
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
    /// The `CODEPAGE` record names a code page without a decoder; text is
    /// decoded as Windows-1252. The observed value is the stored code page.
    CodePage,
    /// The selection of a window pane other than the active one is not read.
    /// Recorded once per worksheet, at its `BOF`, with their number.
    CellSelection,
    /// A `SELECTION` record's active cell lies outside its active range; both
    /// are kept. The observed value is the row in the low and the column in the
    /// high 16 bits.
    ActiveCell,
    /// `WINDOW2` or `WSBOOL` flags the workbook model does not hold (outline
    /// symbols, a custom gridline colour, frozen panes without a split, automatic
    /// page breaks, applied outline styles) are not read. The observed value is
    /// the record's flags.
    ViewFlags,
    /// `SETUP` fields the workbook model does not hold (page order, copies,
    /// draft and black-and-white printing, printed notes, the first page number
    /// and the print resolution) are not read. The observed value is the record's
    /// flags.
    PageSetupFields,
    /// A `SETUP` paper size is a printer-driver identifier (118..=255); it is
    /// kept as stored. The observed value is the paper size.
    PaperSize,
    /// A `FONT` family is outside 0..=5; the font reads with no family. The
    /// observed value is the stored family.
    FontFamily,
    /// A `FONT` record has an empty name; a renderer substitutes its default
    /// face.
    FontName,
    /// An `XF` names font 4, which does not exist, or a font past the font
    /// table; it uses the default font. The observed value is the font index.
    FontReference,
    /// An `XF` names a number format that is neither built in nor defined; it
    /// uses General. The observed value is the format identifier.
    NumberFormatReference,
    /// A cell, `ROW` or `COLINFO` record names an `XF` past the XF table; it
    /// uses the default cell format. The observed value is the XF index.
    XfReference,
    /// The used-attribute flags of a cell `XF`, which say which attributes
    /// come from its parent style, are not read: the cell XF's own attributes
    /// apply. Recorded once, at the first cell XF with a flag clear.
    UsedAttributeFlags,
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
    /// Bytes follow the worksheet's `EOF` record; they are not read.
    /// The observed value is their number.
    TrailingData,
    /// Content beyond a limit of the workbook model (fonts, cell formats,
    /// number formats, text length) was shortened or left out, once per
    /// decision. The ordinal is the sheet's position (zero for the
    /// workbook).
    Biff8Limit,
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
            Self::NonFiniteNumber => "a cell value is not a finite number and reads as blank",
            Self::SubnormalNumber => "a subnormal or negative-zero cell value reads as zero",
            Self::DefinedNames => "defined names are not read",
            Self::EmbeddedChart => "embedded charts are not read",
            Self::DrawingObjects => "drawing objects are not read",
            Self::RichTextRuns => "rich-text formatting runs are not read",
            Self::TextDecoding => {
                "text invalid in the code page was decoded with replacement characters"
            },
            Self::CodePage => "an unsupported code page was read as Windows-1252",
            Self::CellSelection => "the selection of an inactive pane is not read",
            Self::ActiveCell => "the active cell of a selection lies outside its active range",
            Self::ViewFlags => "window or sheet option flags are not read",
            Self::PageSetupFields => "page setup fields are not read",
            Self::PaperSize => "a printer-driver paper size was kept as stored",
            Self::FontFamily => "a font family is out of range",
            Self::FontName => "a font has an empty name",
            Self::FontReference => "a cell format names a font that does not exist",
            Self::NumberFormatReference => "a cell format names an undefined number format",
            Self::XfReference => "a cell, row or column names a cell format that does not exist",
            Self::UsedAttributeFlags => "cell format used-attribute flags are not read",
            Self::OtherRecord => "a record the reader does not interpret is not read",
            Self::DuplicateCell => "a later record replaced a cell at the same position",
            Self::MalformedRecord => "a malformed record was skipped",
            Self::TrailingData => "bytes after the last EOF record are not read",
            Self::Biff8Limit => "content beyond a workbook-model limit was shortened or left out",
        }
    }
}

impl From<Defect> for crate::Defect {
    fn from(defect: Defect) -> Self {
        crate::Defect::Biff4(defect)
    }
}
