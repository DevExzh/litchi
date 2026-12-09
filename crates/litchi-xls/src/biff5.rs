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
//! [`crate::Package::upgrade_to_biff8`] creates an editable copy and reports losses.
//! The source is read-only: every edit, metadata change and ordinary re-serializing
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
//! Those entries name records of the original file. The report can also hold
//! repairs of other classes, made while the internal Excel 97-2003 copy the
//! reader translates the file into was read; such an entry cannot be located
//! in the original file, so its ordinal and observed value are zero.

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
    /// A `NUMBER`, `RK`, `MULRK` or `FORMULA` value is not a finite number
    /// (an infinity or a NaN). Excel 97 and later cells, and XLSX cells,
    /// cannot hold one, so the cell reads as the `#NUM!` error, Excel's error
    /// for a number it cannot represent, and keeps its format. (LibreOffice
    /// keeps the infinity and writes it to XLSX as `INF`.) The observed value
    /// is the high 32 bits of the stored IEEE 754 double: the sign, the
    /// exponent and the top of the fraction, which for an `RK` value are its
    /// stored bits without the two flag bits.
    NonFiniteNumber,
    /// A `NUMBER`, `RK`, `MULRK` or `FORMULA` value is a subnormal number or
    /// negative zero, which Excel 97 and later do not store; it reads as
    /// zero. The observed value is the cell's row.
    SubnormalOrNegativeZero,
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
    /// symbols, a custom gridline colour, frozen panes without a split, the
    /// `WINDOW2` bit 0x0800 these formats do not define, automatic page
    /// breaks, applied outline styles) are not read. The observed value is
    /// the record's flags.
    ViewFlags,
    /// `SETUP` fields the workbook model does not hold are not read. The
    /// observed value has a bit for each one present: 0x01 page order, 0x02
    /// black-and-white printing, 0x04 draft printing, 0x08 printed notes, 0x10
    /// a first page number, 0x20 a print resolution other than 600 dpi and
    /// 0x40 more than one copy.
    PageSetupFields,
    /// A `SETUP` paper size is a printer-driver identifier (118..=255); it is
    /// kept as stored. The observed value is the paper size.
    PaperSize,
    /// A `FONT` family is outside 0..=5; it reads from its low nibble (no
    /// family when that is outside 1..=5 too), as the Excel 97-2003 reader
    /// and LibreOffice read it. The observed value is the stored family.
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
    /// Bytes other than zero padding follow the last substream's `EOF`
    /// record; they are not read. The observed value is their number.
    TrailingData,
    /// Content beyond a limit of the workbook model (fonts, cell formats,
    /// number formats, text length) was shortened or left out, once per
    /// decision. The ordinal is the sheet's position (zero for the
    /// workbook).
    Biff8Limit,
    /// A `FORMAT` record's identifier is one a workbook does not define (a
    /// built-in identifier other than 5-8 and 41-44, or one past 0x01FF), or
    /// repeats an earlier one; the later record is kept. The observed value is
    /// the identifier.
    FormatIdentifier,
    /// A chart sheet, macro sheet, dialog sheet or Visual Basic module is not
    /// read and not listed among the sheets. The ordinal is its
    /// `BOUNDSHEET` record; the observed value is the sheet type (zero for a
    /// dialog sheet, 1 macro, 2 chart, 6 module) or the `BOF` substream type.
    SheetContent,
    /// A `BOUNDSHEET` position does not lead to a worksheet, which is not
    /// read. The ordinal is the `BOUNDSHEET` record; the observed value says
    /// why: 0 no `BOF` there, 1 inside the workbook globals, 2 a position an
    /// earlier entry already names, 3 a substream that does not end (or is cut
    /// short) before the next listed one or the end of the stream.
    SheetPosition,
    /// A substream after the workbook globals that no `BOUNDSHEET` entry
    /// leads to is not read. The ordinal is its `BOF`; the observed value is its
    /// substream type.
    UnlistedSubstream,
    /// A sheet name later Excel versions do not accept (a character of
    /// `: \ * ? / [ ]`, an edge apostrophe, an empty or a repeated name)
    /// was repaired: each such character became `_`, edge apostrophes were
    /// dropped, an empty name became `Sheet` and a repeated one gained a
    /// ` (n)` suffix. The ordinal is the sheet's `BOUNDSHEET` record; the
    /// observed value is the first forbidden character, 0x27 for an edge
    /// apostrophe, zero for an empty name, or the name's length in UTF-16 code
    /// units for a repeated one.
    SheetName,
    /// Every worksheet that is read is hidden, because the visible ones are
    /// not read; a workbook shows at least one sheet, so the first is shown.
    /// The ordinal is zero.
    NoVisibleSheet,
    /// The `WINDOW1` active tab or first visible tab names a hidden
    /// worksheet; it moves to the first visible one, as LibreOffice moves
    /// it. The observed value is the stored tab index.
    HiddenTab,
    /// The Visual Basic project stored beside the workbook is not read. The
    /// ordinal is zero.
    VbaProject,
}

impl Defect {
    /// The record type that carries the entry, in the Excel 5.0/95 record
    /// grammar, for a class tied to one record; `None` for a class an entry
    /// of several record types can carry (named by its observed value for
    /// [`Defect::MalformedRecord`] and [`Defect::OtherRecord`]).
    #[must_use]
    pub const fn record_type(self) -> Option<u16> {
        match self {
            Self::FontFamily | Self::FontName => Some(0x0031),
            Self::FontReference | Self::NumberFormatReference => Some(0x00E0),
            Self::PaperSize | Self::PageSetupFields => Some(0x00A1),
            Self::ActiveCell => Some(0x001D),
            Self::CodePage => Some(0x0042),
            Self::HiddenTab => Some(0x003D),
            Self::SheetName | Self::SheetContent | Self::SheetPosition => Some(0x0085),
            Self::FormatIdentifier => Some(0x041E),
            _ => None,
        }
    }

    /// A short, stable description of what was repaired or not read.
    #[must_use]
    pub const fn description(self) -> &'static str {
        match self {
            Self::FormulaText => {
                "formula text is not read; formula cells keep their cached results"
            },
            Self::MissingStringResult => "a formula's STRING result record is missing",
            Self::NonFiniteNumber => "a cell value is not a finite number and reads as #NUM!",
            Self::SubnormalOrNegativeZero => {
                "a subnormal or negative-zero cell value reads as zero"
            },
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
            Self::OtherRecord => "a record the reader does not interpret is not read",
            Self::DuplicateCell => "a later record replaced a cell at the same position",
            Self::MalformedRecord => "a malformed record was skipped",
            Self::TrailingData => "bytes after the last EOF record are not read",
            Self::Biff8Limit => "content beyond a workbook-model limit was shortened or left out",
            Self::FormatIdentifier => {
                "a number format has an identifier a workbook does not define"
            },
            Self::SheetContent => "a chart, macro, dialog or module sheet is not read",
            Self::SheetPosition => "a BOUNDSHEET position does not lead to a worksheet",
            Self::UnlistedSubstream => "a substream no BOUNDSHEET entry leads to is not read",
            Self::SheetName => "a sheet name later Excel versions do not accept was repaired",
            Self::NoVisibleSheet => "no worksheet read is visible; the first is shown",
            Self::HiddenTab => {
                "the active or first visible tab names a hidden sheet and moves to the first visible one"
            },
            Self::VbaProject => "the Visual Basic project is not read",
        }
    }
}

impl From<Defect> for crate::Defect {
    fn from(defect: Defect) -> Self {
        crate::Defect::Biff5(defect)
    }
}
