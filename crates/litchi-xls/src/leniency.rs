//! Tolerance for non-structural defects in legacy workbooks.
//!
//! Real-world `.xls` producers emit workbooks whose metadata contradicts
//! MS-XLS while the workbook itself is perfectly readable: a `Font` record
//! with a `bFamily` byte outside the enumeration, an `XF` whose `fJustLast`
//! bit is set without distributed alignment, a cell whose `ixfe` names an
//! XF index that does not exist. Excel opens all of these; this reader
//! repairs them the same way and *records* every repair, so a caller can
//! enumerate exactly what changed through [`ToleranceReport`]. Nothing is
//! swallowed silently, and nothing outside the two closed enumerations
//! changes — record framing, stream grammar, and encryption remain hard
//! errors under every [`Leniency`] variant.
//!
//! **Excel-compatible repairs** are applied under every [`Leniency`] variant,
//! including the default [`Leniency::Strict`]. They cover references MS-XLS
//! makes a producer obligation but defines no reader-side refusal for —
//! bytes Excel and LibreOffice read past without complaint, so rejecting
//! them would cost the caller a whole worksheet over metadata that cannot
//! change what a conforming workbook means. Each substitutes the value
//! documented on the corresponding [`CellFormatDefect`], [`EncodingDefect`],
//! [`PaletteDefect`], [`SheetDefect`], or [`SharedStringDefect`] variant.
//! The compound-file repairs the container reader applied while the
//! workbook's OLE file was opened join the same report as
//! [`Defect::Container`] entries, ahead of every BIFF-level repair, and the
//! property-set repairs made while the eager [`crate::raw::Reader`] open reads
//! the standard metadata streams join it as [`Defect::PropertySet`] entries,
//! after them. (The source-backed owner reads no metadata stream, so its
//! report never lists a property-set repair.)
//!
//! The `Font`, `XF` and `XFCRC` classes of [`FormattingDefect`] are
//! Excel-compatible repairs too (see [`FormattingDefect::applies_by_default`]):
//! LibreOffice and POI read those fields without validating them. Each
//! substitute matches LibreOffice's reading or keeps the stored value, except
//! that an out-of-range font height or weight is clamped into its range.
//!
//! **Opt-in repairs** trade strictness for reach behind explicit [`Leniency`]
//! variants. A `Format` record whose character count overstates its payload
//! ([`FormattingDefect::FormatStringOverrun`]) is read truncated only under
//! [`Leniency::TolerateFormattingDefects`]; under [`Leniency::Strict`] it
//! remains a hard error, because the truncated number-format code is a value
//! the file did not contain. Worksheet
//! names that break the MS-XLS naming rules ([`SheetNameDefect`]) are kept
//! verbatim only under [`Leniency::TolerateSheetNameDefects`];
//! [`Leniency::TolerateAllDefects`] enables both opt-in classes.

use super::error::{Error, Result};

/// The standard OLE property-set streams carrying the workbook metadata, each
/// with the repair recorded when the stream is not a readable property set.
const PROPERTY_SET_STREAMS: [(&str, litchi_ole_common::leniency::StreamDefect); 2] = [
    (
        "\u{0005}SummaryInformation",
        litchi_ole_common::leniency::StreamDefect::UnreadableSummaryInformation,
    ),
    (
        "\u{0005}DocumentSummaryInformation",
        litchi_ole_common::leniency::StreamDefect::UnreadableDocumentSummaryInformation,
    ),
];

/// Upper bound on individually recorded defects.
///
/// A hostile or merely enormous workbook must not be able to make the report
/// grow without limit. Defects beyond this bound are counted, not stored; see
/// [`ToleranceReport::unrecorded`].
const MAX_RECORDED_DEFECTS: usize = 1024;

/// How the reader treats non-structural formatting defects.
///
/// Structural defects — malformed record framing, a broken workbook stream
/// grammar, or unsupported/absent decryption material — are hard errors under
/// every variant. The Excel-compatible repairs ([`CellFormatDefect`],
/// [`EncodingDefect`], [`PaletteDefect`], [`SheetDefect`],
/// [`SharedStringDefect`], [`WorksheetDefect`], [`WorkbookDefect`] and the
/// container and property-set classes) are applied and recorded under every
/// variant, including [`Leniency::Strict`].
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
pub enum Leniency {
    /// The opt-in [`FormattingDefect`] and [`SheetNameDefect`] classes are
    /// hard errors; every Excel-compatible repair is still applied.
    ///
    /// This is the default: the opt-in [`FormattingDefect`] classes are
    /// rejected, while the [`CellFormatDefect`] repairs and the
    /// [`FormattingDefect`] classes Excel itself applies (see
    /// [`FormattingDefect::applies_by_default`]) are still performed and
    /// recorded in the [`ToleranceReport`].
    #[default]
    Strict,
    /// Repair and record the cosmetic defects listed by [`FormattingDefect`].
    ///
    /// Each repair substitutes the value documented on the corresponding
    /// [`FormattingDefect`] variant and appends a [`ToleratedDefect`] to
    /// the workbook's [`ToleranceReport`].
    TolerateFormattingDefects,
    /// Repair and record the worksheet-name defects listed by
    /// [`SheetNameDefect`].
    ///
    /// Each name is kept verbatim and the repair is recorded as a
    /// [`ToleratedDefect`]; sheets stay addressable by index. The opt-in
    /// [`FormattingDefect`] classes are still rejected.
    TolerateSheetNameDefects,
    /// Repair and record every opt-in class: both the [`FormattingDefect`]
    /// and the [`SheetNameDefect`] classes.
    TolerateAllDefects,
}

impl Leniency {
    /// Whether formatting defects are repaired rather than rejected.
    #[must_use]
    pub fn tolerates_formatting_defects(self) -> bool {
        matches!(
            self,
            Leniency::TolerateFormattingDefects | Leniency::TolerateAllDefects
        )
    }

    /// Whether worksheet-name defects are repaired rather than rejected.
    #[must_use]
    pub fn tolerates_sheet_name_defects(self) -> bool {
        matches!(
            self,
            Leniency::TolerateSheetNameDefects | Leniency::TolerateAllDefects
        )
    }
}

/// The class of cosmetic formatting defect a read is allowed to repair.
///
/// This enumeration is closed by design: it is the exhaustive contract of what
/// [`Leniency::TolerateFormattingDefects`] may change about a workbook. The
/// classes [`FormattingDefect::applies_by_default`] names are repaired under
/// every [`Leniency`] variant; the others only under that opt-in.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum FormattingDefect {
    /// `Font.bFamily` (MS-XLS 2.4.122) held a value outside `0..=5`.
    ///
    /// Read from its low nibble, as LibreOffice reads it: a nibble of 1..=5
    /// names that family (0x22 reads as Swiss) and any other reads as
    /// `NotApplicable` (0x20, the byte most such producers write), the value
    /// MS-XLS
    /// assigns to a font whose family is unspecified. `bFamily` is a
    /// substitution hint for absent fonts; it never changes the glyphs a
    /// conforming reader selects.
    FontFamily,
    /// `Font.cch` was zero, so the record declared a nameless font.
    ///
    /// Repaired to an empty font name. Callers that render text fall back to
    /// their own default face exactly as they would for an unknown name.
    FontNameEmpty,
    /// `XF.fJustLast` was set without `alcH` being `Distributed`.
    ///
    /// Repaired by clearing the justify-last-line flag, which is the only
    /// reading under which the surviving horizontal alignment is meaningful.
    AlignmentJustifyLastLine,
    /// `XFCRC.cxfs` (MS-XLS 2.4.354) disagreed with the number of `XF` records.
    ///
    /// Repaired by trusting the records that were actually parsed. `XFCRC` is a
    /// redundant integrity summary; the `XF` records themselves are the data.
    ExtendedFormatCountMismatch,
    /// A `Format` record's `cch` claimed more characters than its payload held.
    ///
    /// Repaired by decoding only the characters the record actually contains,
    /// which yields a truncated but well-formed number-format code.
    FormatStringOverrun,
    /// `Font.dyHeight` was neither zero nor within `20..=8191` twips.
    ///
    /// Repaired by clamping into `20..=8191`.
    FontHeight,
    /// `Font.icv` was not a valid `Icv`.
    ///
    /// Repaired to 0x7FFF, the automatic (window-text) font color.
    FontColor,
    /// `Font.bls` was neither zero nor within `100..=1000`.
    ///
    /// Repaired by clamping into `100..=1000`.
    FontWeight,
    /// `Font.sss` (escapement) was outside `0..=2`.
    ///
    /// Repaired to `Normal`: no superscript or subscript.
    FontEscapement,
    /// `Font.uls` was not one of the five defined underline styles.
    ///
    /// Repaired to `None`: LibreOffice reads an undefined style as no
    /// underline.
    FontUnderline,
    /// `Font.bCharSet` was outside the character-set enumeration.
    ///
    /// Repaired to `Default` (1). The name and glyphs are unaffected; BIFF8
    /// font names are stored as Unicode.
    FontCharset,
    /// `Font.cch` exceeded 31 characters, though the payload held them all.
    ///
    /// Repaired by keeping the whole name as stored.
    FontNameLength,
    /// The font name contained a NUL character.
    ///
    /// Repaired by keeping the name as stored, NUL included.
    FontNameNul,
    /// The workbook held fewer than the four `Font` records MS-XLS requires.
    ///
    /// Repaired by indexing the font table as read; references to an absent
    /// font resolve to no font.
    FontCount,
    /// A `Font` record (MS-XLS 2.4.122) held bytes after the name its `cch`
    /// declares.
    ///
    /// Repaired by reading the name by `cch` and ignoring the rest, as
    /// LibreOffice and POI read it. The observed value is the number of
    /// trailing bytes.
    FontTrailingBytes,
}

impl FormattingDefect {
    /// Whether this class is repaired under every [`Leniency`] variant,
    /// including [`Leniency::Strict`].
    ///
    /// True for every `Font`, `XF` and `XFCRC` class: LibreOffice and POI
    /// read those fields without validating them, and each substitute
    /// matches LibreOffice's reading (the low nibble of `bFamily`, no
    /// underline for an undefined `uls`, automatic for an unknown colour,
    /// `XFCRC` ignored) or keeps the stored value, except that
    /// [`FormattingDefect::FontHeight`] and [`FormattingDefect::FontWeight`]
    /// clamp the value into its range. False for
    /// [`FormattingDefect::FormatStringOverrun`], whose repair truncates a
    /// number-format code.
    #[must_use]
    pub fn applies_by_default(self) -> bool {
        !matches!(self, FormattingDefect::FormatStringOverrun)
    }

    /// The BIFF record type whose payload carried the defect.
    #[must_use]
    pub fn record_type(self) -> u16 {
        match self {
            FormattingDefect::FontFamily
            | FormattingDefect::FontNameEmpty
            | FormattingDefect::FontHeight
            | FormattingDefect::FontColor
            | FormattingDefect::FontWeight
            | FormattingDefect::FontEscapement
            | FormattingDefect::FontUnderline
            | FormattingDefect::FontCharset
            | FormattingDefect::FontNameLength
            | FormattingDefect::FontNameNul
            | FormattingDefect::FontCount
            | FormattingDefect::FontTrailingBytes => super::font::FONT_RECORD_TYPE,
            FormattingDefect::AlignmentJustifyLastLine => super::number_format::XF_RECORD,
            FormattingDefect::ExtendedFormatCountMismatch => super::number_format::XFCRC_RECORD,
            FormattingDefect::FormatStringOverrun => super::number_format::FORMAT_RECORD,
        }
    }

    /// A stable, allocation-free description of the defect class.
    #[must_use]
    pub fn description(self) -> &'static str {
        match self {
            FormattingDefect::FontFamily => "Font family byte is outside the enumeration",
            FormattingDefect::FontNameEmpty => "Font record declares an empty name",
            FormattingDefect::AlignmentJustifyLastLine => {
                "XF justify-last-line is set without distributed horizontal alignment"
            },
            FormattingDefect::ExtendedFormatCountMismatch => {
                "XFCRC disagrees with the number of XF records"
            },
            FormattingDefect::FormatStringOverrun => {
                "Format record character count overstates its payload"
            },
            FormattingDefect::FontHeight => "Font height is outside 20..=8191 twips",
            FormattingDefect::FontColor => "Font color index is not a valid Icv",
            FormattingDefect::FontWeight => "Font weight is outside 100..=1000",
            FormattingDefect::FontEscapement => "Font escapement is outside the enumeration",
            FormattingDefect::FontUnderline => "Font underline style is outside the enumeration",
            FormattingDefect::FontCharset => "Font character set is outside the enumeration",
            FormattingDefect::FontNameLength => "Font name is longer than 31 characters",
            FormattingDefect::FontNameNul => "Font name contains a NUL character",
            FormattingDefect::FontCount => "Workbook has fewer than four Font records",
            FormattingDefect::FontTrailingBytes => "Font record holds bytes after its name",
        }
    }
}

/// The class of worksheet-name defect an opt-in read is allowed to repair.
///
/// MS-XLS 2.4.28 constrains `BoundSheet8.stName` only as a producer
/// obligation; POI performs no name validation on read and LibreOffice opens
/// and renames. Because a name is how formulas and callers address a sheet,
/// accepting one that breaks the rules is a judgment call, so these repairs
/// apply only under [`Leniency::TolerateSheetNameDefects`] (or
/// [`Leniency::TolerateAllDefects`]). Every repair keeps the name exactly as
/// stored; nothing is renamed.
///
/// This enumeration is closed by design: it is the exhaustive contract of
/// what the opt-in may change about a workbook.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum SheetNameDefect {
    /// The name was empty.
    Empty,
    /// The name had more than 31 UTF-16 code units.
    TooLong,
    /// The name contained NUL, U+0003, or one of `: \ * ? / [ ]`.
    ForbiddenCharacter,
    /// The name began or ended with an apostrophe.
    EdgeApostrophe,
    /// The name repeated, ignoring case, the name of an earlier sheet.
    ///
    /// Both sheets are kept; a lookup by name resolves to the earlier one,
    /// while every sheet stays addressable by index.
    Duplicate,
}

impl SheetNameDefect {
    /// The BIFF record type whose payload carried the defect: `BoundSheet8`.
    #[must_use]
    pub fn record_type(self) -> u16 {
        BOUND_SHEET_RECORD
    }

    /// A stable, allocation-free description of the defect class.
    #[must_use]
    pub fn description(self) -> &'static str {
        match self {
            SheetNameDefect::Empty => "BoundSheet8 declares an empty sheet name",
            SheetNameDefect::TooLong => "Sheet name is longer than 31 UTF-16 code units",
            SheetNameDefect::ForbiddenCharacter => "Sheet name contains a forbidden character",
            SheetNameDefect::EdgeApostrophe => "Sheet name begins or ends with an apostrophe",
            SheetNameDefect::Duplicate => "Sheet name repeats an earlier sheet name, ignoring case",
        }
    }
}

/// `BoundSheet8` (MS-XLS 2.4.28).
const BOUND_SHEET_RECORD: u16 = 0x0085;

/// The class of cell-format defect the reader repairs the way Excel repairs it.
///
/// This enumeration is closed by design: it is the exhaustive contract of the
/// repairs a read applies under every [`Leniency`] variant, including
/// [`Leniency::Strict`]. Each one matches what Excel and LibreOffice do with
/// references MS-XLS leaves a producer obligation, so applying it never
/// changes what a conforming workbook means.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum CellFormatDefect {
    /// A cell, row, or column record's `ixfe` named an XF index that cannot
    /// format a cell: it was out of range, named a reserved style slot
    /// (1–14), or named a style XF.
    ///
    /// MS-XLS 2.5.115 CellIXF makes a valid reference a producer obligation
    /// and defines no reader-side refusal. Excel renders the cell with
    /// default formatting and LibreOffice clamps to the default XF, so the
    /// reader substitutes the default cell XF — the mandatory first cell XF
    /// at index 15 (MS-XLS 2.4.353). Only styling falls back; the cell's
    /// value is never touched.
    XfReference,
    /// `XF.alcV` (MS-XLS 2.4.353) was 5–7, outside the enumeration.
    ///
    /// Repaired to bottom alignment, the default LibreOffice substitutes.
    AlignmentVertical,
    /// `XF.trot` was 181–254, outside the defined rotations.
    ///
    /// Repaired to no rotation.
    AlignmentRotation,
    /// The reserved bit of `XF.cIndent`'s byte (0x20) was set.
    ///
    /// Ignored, as MS-XLS directs: "MUST be zero, and MUST be ignored".
    AlignmentReservedBit,
    /// `XF.iReadOrder` was 3, outside the enumeration.
    ///
    /// Repaired to context reading order.
    AlignmentReadingOrder,
    /// An `XF` border line style was greater than 13.
    ///
    /// Repaired to no border, the default LibreOffice substitutes.
    BorderStyle,
    /// `XF.fls` was greater than 18.
    ///
    /// Repaired to no fill, the default LibreOffice substitutes.
    FillPattern,
    /// `XF` diagonal direction flags and diagonal style contradicted each
    /// other: a direction without a style, or a style without a direction.
    ///
    /// Kept exactly as stored; such a diagonal draws no line, as in
    /// LibreOffice.
    DiagonalBorder,
    /// An `XF` border or fill color index named no palette entry
    /// (0x42–0x7E).
    ///
    /// Repaired to 0x7F, the automatic color.
    ColorIndex,
    /// `XF.ifmt` named neither a built-in format nor a `Format` record.
    ///
    /// Repaired to General (0), the format Excel renders such a cell with.
    NumberFormatReference,
    /// A `DXF` number-format property named neither a built-in format nor a
    /// `Format` record.
    ///
    /// Repaired to General (0).
    DxfNumberFormatReference,
    /// A `Format` record's `ifmt` (MS-XLS 2.4.126) was outside the ranges a
    /// workbook may define.
    ///
    /// The record is kept, as LibreOffice keeps it, so an `XF` naming the
    /// identifier still resolves to its code.
    FormatIdentifier,
    /// A style `XF` had the `f123Prefix` bit set.
    ///
    /// Ignored: the quote prefix is a cell-XF property.
    StylePrefix,
    /// `XF.ifnt` was the reserved index 4 or above 1022.
    ///
    /// Repaired to font 0, the default font Excel renders the cell with.
    FontReference,
    /// The `XFCRC` record's future-record header type or reserved bytes were
    /// wrong.
    ///
    /// Ignored, as MS-XLS directs ("MUST be zero, and MUST be ignored").
    XfcrcReserved,
    /// `XFCRC.cxfs` was outside `16..=4050`.
    ///
    /// The redundant summary is discarded; the `XF` records themselves are
    /// the data.
    XfcrcCount,
    /// A cell `XF`'s `ixfParent` (MS-XLS 2.4.353) named an XF index past the
    /// table or a cell XF rather than a style XF.
    ///
    /// The cell XF inherits from the Normal style XF 0 instead, the style
    /// LibreOffice falls back to.
    ParentStyle,
    /// An `XFExt` record (MS-XLS 2.4.355) extended an XF index past the XF
    /// table.
    ///
    /// The extension formats no cell and is dropped from the formatting
    /// model; its record bytes are kept.
    XfExtReference,
    /// A `Format` record's code (MS-XLS 2.4.126) held a UTF-16 surrogate
    /// without its pair.
    ///
    /// Each unpaired surrogate reads as U+FFFD, the one substitute a Unicode
    /// string allows; the rest of the code is kept. The ordinal is the
    /// record's ordinal among the `Format` records; the observed value is
    /// the first unpaired unit.
    FormatStringUnicode,
}

impl CellFormatDefect {
    /// The BIFF record type whose payload carried the defect, or `None` when
    /// the carrying record varies per occurrence.
    #[must_use]
    pub fn record_type(self) -> Option<u16> {
        match self {
            CellFormatDefect::XfReference => None,
            CellFormatDefect::AlignmentVertical
            | CellFormatDefect::AlignmentRotation
            | CellFormatDefect::AlignmentReservedBit
            | CellFormatDefect::AlignmentReadingOrder
            | CellFormatDefect::BorderStyle
            | CellFormatDefect::FillPattern
            | CellFormatDefect::DiagonalBorder
            | CellFormatDefect::ColorIndex
            | CellFormatDefect::NumberFormatReference
            | CellFormatDefect::StylePrefix
            | CellFormatDefect::FontReference
            | CellFormatDefect::ParentStyle => Some(super::number_format::XF_RECORD),
            CellFormatDefect::XfExtReference => Some(super::xf_ext::XF_EXT_RECORD_TYPE),
            CellFormatDefect::DxfNumberFormatReference => {
                Some(super::differential_format::DXF_RECORD_TYPE)
            },
            CellFormatDefect::FormatIdentifier | CellFormatDefect::FormatStringUnicode => {
                Some(super::number_format::FORMAT_RECORD)
            },
            CellFormatDefect::XfcrcReserved | CellFormatDefect::XfcrcCount => {
                Some(super::number_format::XFCRC_RECORD)
            },
        }
    }

    /// A stable, allocation-free description of the defect class.
    #[must_use]
    pub fn description(self) -> &'static str {
        match self {
            CellFormatDefect::XfReference => {
                "Cell, row, or column references an XF that cannot format a cell"
            },
            CellFormatDefect::AlignmentVertical => {
                "XF vertical alignment is outside the enumeration"
            },
            CellFormatDefect::AlignmentRotation => "XF text rotation is outside 0..=180 and 255",
            CellFormatDefect::AlignmentReservedBit => "XF indentation reserved bit is set",
            CellFormatDefect::AlignmentReadingOrder => {
                "XF reading order is outside the enumeration"
            },
            CellFormatDefect::BorderStyle => "XF border style is outside the enumeration",
            CellFormatDefect::FillPattern => "XF fill pattern is outside the enumeration",
            CellFormatDefect::DiagonalBorder => {
                "XF diagonal border direction and style contradict each other"
            },
            CellFormatDefect::ColorIndex => "XF border or fill color index names no palette entry",
            CellFormatDefect::NumberFormatReference => {
                "XF number format identifier resolves to no format"
            },
            CellFormatDefect::DxfNumberFormatReference => {
                "DXF number format identifier resolves to no format"
            },
            CellFormatDefect::FormatIdentifier => {
                "Format record identifier is outside the permitted ranges"
            },
            CellFormatDefect::StylePrefix => "Style XF has the f123Prefix bit set",
            CellFormatDefect::FontReference => "XF font index is reserved or out of range",
            CellFormatDefect::XfcrcReserved => "XFCRC header or reserved fields are nonzero",
            CellFormatDefect::XfcrcCount => "XFCRC count is outside 16..=4050",
            CellFormatDefect::ParentStyle => "Cell XF parent is not a style XF",
            CellFormatDefect::XfExtReference => "XFExt extends an XF past the XF table",
            CellFormatDefect::FormatStringUnicode => {
                "Format code holds an unpaired UTF-16 surrogate"
            },
        }
    }
}

/// The class of text-encoding defect the reader repairs the way Excel and
/// LibreOffice repair it.
///
/// Like [`CellFormatDefect`], every class here is repaired and recorded under
/// every [`Leniency`] variant, including [`Leniency::Strict`]: the repair
/// decodes text lossily instead of discarding the workbook, and BIFF8 stores
/// almost all text as UTF-16 regardless.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum EncodingDefect {
    /// The `CODEPAGE` record (MS-XLS 2.4.52) named a code page this reader
    /// has no exact codec for.
    ///
    /// The raw value is kept in the report, and byte-stream text decodes
    /// through Windows-1252 — the default `CODEPAGE` MS-XLS assumes when the
    /// record is absent, and the page LibreOffice and POI fall back to. The
    /// page is total, so every byte still decodes to some character.
    UnsupportedCodePage,
    /// A `Label` cell's text held an unpaired UTF-16 surrogate.
    ///
    /// Each unpaired surrogate decodes to U+FFFD, exactly as POI and
    /// LibreOffice decode it; every well-formed character survives.
    LabelSurrogate,
    /// A `Font` record's name held an unpaired UTF-16 surrogate.
    ///
    /// Each unpaired surrogate decodes to U+FFFD.
    FontNameSurrogate,
}

impl EncodingDefect {
    /// The BIFF record type whose payload carried the defect.
    #[must_use]
    pub fn record_type(self) -> Option<u16> {
        match self {
            EncodingDefect::UnsupportedCodePage => Some(CODEPAGE_RECORD),
            EncodingDefect::LabelSurrogate => Some(LABEL_RECORD),
            EncodingDefect::FontNameSurrogate => Some(super::font::FONT_RECORD_TYPE),
        }
    }

    /// A stable, allocation-free description of the defect class.
    #[must_use]
    pub fn description(self) -> &'static str {
        match self {
            EncodingDefect::UnsupportedCodePage => {
                "CODEPAGE names a code page without a supported codec"
            },
            EncodingDefect::LabelSurrogate => "Label cell text has an unpaired UTF-16 surrogate",
            EncodingDefect::FontNameSurrogate => "Font name has an unpaired UTF-16 surrogate",
        }
    }
}

/// `Label` (MS-XLS 2.4.148).
const LABEL_RECORD: u16 = 0x0204;

/// The class of shared-string defect the reader repairs the way Excel, POI,
/// and LibreOffice repair it.
///
/// Repaired and recorded under every [`Leniency`] variant: each repair keeps
/// every well-formed string and the cell grid intact instead of discarding
/// the whole shared-string table — and with it the workbook — over one
/// string.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum SharedStringDefect {
    /// A shared string's text held an unpaired UTF-16 surrogate.
    ///
    /// Each unpaired surrogate decodes to U+FFFD.
    UnpairedSurrogate,
    /// A shared string's phonetic (`ExtRst`) text held an unpaired UTF-16
    /// surrogate.
    ///
    /// Each unpaired surrogate decodes to U+FFFD.
    PhoneticSurrogate,
    /// A rich-text formatting run started past the string's text or did not
    /// start after the previous run.
    ///
    /// The run is dropped; the surrounding runs and the text are kept.
    FormattingRun,
    /// A phonetic (`ExtRst`) run pointed outside its texts or did not follow
    /// the previous run, or the runs together overran the base string.
    ///
    /// The offending run is dropped — every run, for an overrun — and the
    /// phonetic text is kept.
    PhoneticRun,
}

impl SharedStringDefect {
    /// The BIFF record type whose payload carried the defect: `SST`.
    #[must_use]
    pub fn record_type(self) -> u16 {
        SST_RECORD
    }

    /// A stable, allocation-free description of the defect class.
    #[must_use]
    pub fn description(self) -> &'static str {
        match self {
            SharedStringDefect::UnpairedSurrogate => {
                "Shared string has an unpaired UTF-16 surrogate"
            },
            SharedStringDefect::PhoneticSurrogate => {
                "Shared string phonetic text has an unpaired UTF-16 surrogate"
            },
            SharedStringDefect::FormattingRun => {
                "Shared string formatting run is out of order or past its text"
            },
            SharedStringDefect::PhoneticRun => "Shared string phonetic run is invalid",
        }
    }
}

/// `SST` (MS-XLS 2.4.265).
const SST_RECORD: u16 = 0x00FC;

/// The first unpaired surrogate in `units`, if any: the code unit an
/// [`EncodingDefect`] or [`SharedStringDefect`] surrogate repair reports.
pub(crate) fn first_unpaired_surrogate(units: impl IntoIterator<Item = u16>) -> Option<u16> {
    char::decode_utf16(units).find_map(|unit| unit.err().map(|error| error.unpaired_surrogate()))
}

/// `CODEPAGE` (MS-XLS 2.4.52).
const CODEPAGE_RECORD: u16 = 0x0042;

/// The class of `Palette` defect the reader repairs the way Excel repairs it.
///
/// Repaired and recorded under every [`Leniency`] variant: each repair
/// follows a MS-XLS "MUST be ignored" directive or the reading LibreOffice
/// and POI apply, and none can change a conforming workbook.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum PaletteDefect {
    /// One or more `LongRGB.reserved` bytes (MS-XLS 2.5.177) were nonzero.
    ///
    /// The bytes are ignored, as the specification directs; the colors are
    /// read from the red, green, and blue bytes alone.
    ReservedByte,
    /// `Palette.ccv` (MS-XLS 2.4.188) was not 56, though the payload held
    /// exactly `ccv` entries.
    ///
    /// The first 56 entries are used and any missing entry keeps its default
    /// color, as LibreOffice and POI read a short or long palette.
    ColorCount,
    /// The workbook globals held more than one `Palette` record.
    ///
    /// The last record wins, as in Excel and LibreOffice.
    Duplicate,
}

impl PaletteDefect {
    /// The BIFF record type whose payload carried the defect: `Palette`.
    #[must_use]
    pub fn record_type(self) -> u16 {
        PALETTE_RECORD
    }

    /// A stable, allocation-free description of the defect class.
    #[must_use]
    pub fn description(self) -> &'static str {
        match self {
            PaletteDefect::ReservedByte => "Palette LongRGB reserved byte is nonzero",
            PaletteDefect::ColorCount => "Palette declares a color count other than 56",
            PaletteDefect::Duplicate => "Workbook globals contain more than one Palette record",
        }
    }
}

/// `Palette` (MS-XLS 2.4.188).
const PALETTE_RECORD: u16 = 0x0092;

/// The class of `BoundSheet8` defect the reader repairs the way Excel and
/// LibreOffice repair it.
///
/// Repaired and recorded under every [`Leniency`] variant. Worksheet-name
/// rule violations are a separate, opt-in class: see [`SheetNameDefect`].
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum SheetDefect {
    /// Reserved `stName` option bits (MS-XLS 2.5.294 `ShortXLUnicodeString`)
    /// were set.
    ///
    /// The bits are ignored, as the specification directs and as the
    /// `Format` and `SST` parsers already ignore the identical bits.
    ReservedNameFlags,
    /// `hsState` (MS-XLS 2.4.28) was 3, outside the visibility enumeration.
    ///
    /// Repaired to very hidden — the most restrictive state — so a sheet the
    /// producer meant to hide is never surfaced.
    Visibility,
    /// `dt` (MS-XLS 2.4.28) was outside the sheet-type enumeration.
    ///
    /// Repaired to worksheet, as LibreOffice reads it.
    SheetType,
    /// The record's payload continued past the sheet name.
    ///
    /// The trailing bytes are ignored, as POI and LibreOffice ignore them.
    TrailingBytes,
}

impl SheetDefect {
    /// The BIFF record type whose payload carried the defect: `BoundSheet8`.
    #[must_use]
    pub fn record_type(self) -> u16 {
        BOUND_SHEET_RECORD
    }

    /// A stable, allocation-free description of the defect class.
    #[must_use]
    pub fn description(self) -> &'static str {
        match self {
            SheetDefect::ReservedNameFlags => "BoundSheet8 name has reserved option bits set",
            SheetDefect::Visibility => "BoundSheet8 visibility is outside the enumeration",
            SheetDefect::SheetType => "BoundSheet8 sheet type is outside the enumeration",
            SheetDefect::TrailingBytes => "BoundSheet8 payload continues past the sheet name",
        }
    }
}

/// The class of worksheet-record defect the reader repairs the way Excel,
/// LibreOffice and Apache POI repair it.
///
/// Repaired and recorded under every [`Leniency`] variant. Each class is a
/// field `[MS-XLS]` constrains as a producer obligation that Excel itself is
/// documented to break; the repair reads the record's other fields as
/// written, and the record bytes are kept.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum WorksheetDefect {
    /// A `WINDOW2` zoom field (`wScaleSLV` or `wScaleNormal`, MS-XLS
    /// 2.4.346) was neither zero nor within `10..=400`.
    ///
    /// Read as the default zoom (`None`). MS-XLS product notes 144 and 145
    /// say Excel truncates both fields into a byte when saving; LibreOffice
    /// and POI read any value.
    ZoomLevel,
    /// A `Formula` record (MS-XLS 2.4.127) set `fShrFmla` while its `rgce`
    /// was a complete token stream rather than a `PtgExp`.
    ///
    /// Only a formula that is part of a shared formula must begin with
    /// `PtgExp`; this one carries its own tokens, so the stale flag is
    /// ignored and the cell reads as an ordinary formula, as POI's
    /// `FormulaRecordAggregate` documents for files Excel writes. The
    /// explicit [`crate::CompatibilityProfile::SharedFormulaFlagWithoutPtgExpV1`]
    /// keeps the flag instead and reports
    /// [`crate::formula_metadata::Defect::SharedFlagWithoutPtgExp`].
    SharedFormulaFlag,
    /// A `ROW` record (MS-XLS 2.4.221) stored `colMic` 256 with `colMac`
    /// equal to it.
    ///
    /// MS-XLS defines equal bounds as a row without cells, so the record is
    /// read as such an empty row, its span kept as stored. Producers write
    /// 256 for both bounds of an empty formatted row. The ordinal is the
    /// zero-based row; the observed value is `colMic`.
    RowColumnSpan,
    /// A `HorizontalPageBreaks` break (MS-XLS 2.5.160 `HorzBrk`) had an
    /// empty or reversed column range, or one ending past column 16383.
    ///
    /// The break is read at its stored row, spanning columns 0 to 255, the
    /// full BIFF8 width Excel and LibreOffice write. LibreOffice reads only
    /// the row. The ordinal is the record's byte offset in the Workbook
    /// stream; the observed value is the stored `colEnd`.
    HorizontalPageBreakRange,
    /// A `VerticalPageBreaks` break (MS-XLS 2.5.276 `VertBrk`) had an empty
    /// or reversed row range, or a column past 255.
    ///
    /// The break is read spanning rows 0 to 65535, and a column past 255 is
    /// clamped to 255. The ordinal is the record's byte offset in the
    /// Workbook stream; the observed value is the stored `rowEnd`.
    VerticalPageBreakRange,
    /// The breaks of a `HorizontalPageBreaks` record (MS-XLS 2.4.142) were
    /// not sorted or overlapped.
    ///
    /// The breaks are kept in stored order. The ordinal is the record's
    /// byte offset in the Workbook stream; the observed value is the
    /// zero-based index of the first break out of order.
    HorizontalPageBreakOrder,
    /// The breaks of a `VerticalPageBreaks` record (MS-XLS 2.4.343) were not
    /// sorted or overlapped.
    ///
    /// The breaks are kept in stored order. The ordinal is the record's
    /// byte offset in the Workbook stream; the observed value is the
    /// zero-based index of the first break out of order.
    VerticalPageBreakOrder,
    /// A `ScenMan` record (MS-XLS 2.4.246) selected or showed a scenario
    /// index outside its scenario list.
    ///
    /// The selection reads as no scenario. Excel writes `isnCur` 0 in a
    /// sheet without scenarios. The ordinal is the record's byte offset in
    /// the Workbook stream; the observed value is the stored index.
    ScenarioSelection,
    /// A `Setup` record (MS-XLS 2.4.257) named a paper size in the reserved
    /// range 118..=255.
    ///
    /// The identifier is kept as stored: printer drivers assign their own
    /// paper identifiers, and LibreOffice and POI read any value. The
    /// ordinal is the record's byte offset in the Workbook stream; the
    /// observed value is the paper size.
    PaperSize,
    /// A `Window2` record (MS-XLS 2.4.346) disagreed with itself about the
    /// gridline color: `icvHdr` was above 64, or was 64 exactly when
    /// `fDefaultHdr` was clear.
    ///
    /// The gridlines read as drawn in the default color (`fDefaultHdr` set,
    /// `icvHdr` 64). The ordinal is the record's byte offset in the
    /// Workbook stream; the observed value is the stored `icvHdr`.
    GridlineColor,
    /// A `Pane` record (MS-XLS 2.4.189) stored a right-pane column past 255.
    ///
    /// Without a vertical split the column reads as 0; with one, as 255.
    /// Producers write 16384 for a sheet that has no vertical split. The
    /// ordinal is the record's byte offset in the Workbook stream; the
    /// observed value is the stored `colLeft`.
    PaneColumn,
    /// A `Selection` record (MS-XLS 2.4.248) placed its active cell outside
    /// its active range.
    ///
    /// The active cell and the ranges are kept as stored; LibreOffice reads
    /// them independently. The ordinal is the byte offset of the view's
    /// `Window2` record in the Workbook stream; the observed value is the
    /// active row, with the active column in bits 16..24.
    SelectionActiveCell,
    /// A worksheet layout record (`Guts`, `DefaultRowHeight`, `WsBool` or
    /// `DefColWidth`) appeared after one MS-XLS 2.1.7.20.5 orders behind it,
    /// or `DefColWidth` followed `Dimensions`.
    ///
    /// Each record is an independent setting and is read where it stands.
    /// The ordinal is the record's byte offset in the Workbook stream; the
    /// observed value is its record type, while
    /// [`WorksheetDefect::record_type`] names `Guts`, the block's first
    /// record.
    LayoutRecordOrder,
    /// A `ColInfo` record (MS-XLS 2.4.53) stood outside the COLUMNS
    /// collection that `DefColWidth` opens.
    ///
    /// The record still describes its columns and is read where it stands.
    /// The ordinal is its first column; the observed value its last column.
    ColumnInfoOrder,
    /// A `CalcSaveRecalc` record (MS-XLS 2.4.37) stored a value other than
    /// 0 or 1.
    ///
    /// Read as set, as LibreOffice reads any nonzero value. The ordinal is
    /// the record's byte offset in the Workbook stream; the observed value
    /// is the stored value.
    SaveRecalcValue,
    /// A worksheet carried `ObjProtect`, `ScenarioProtect` or `Password`
    /// without the `Protect` record that enables protection, or a `Protect`
    /// record storing 0.
    ///
    /// The sheet reads as unprotected, the details dropped: without
    /// `Protect` they protect nothing. The ordinal is the byte offset of the
    /// first such record in the Workbook stream; the observed value is zero.
    ProtectionWithoutProtect,
    /// A `HeaderFooter` record (MS-XLS 2.4.137) was shorter than its 38-byte
    /// fixed part.
    ///
    /// The record carries no decodable text and is read as absent. The
    /// ordinal is the record's byte offset in the Workbook stream; the
    /// observed value is its length.
    HeaderFooterTruncated,
    /// An `HLink` record (MS-XLS 2.4.140) held a `HyperlinkString`
    /// ([MS-OSHARED] 2.3.7.9) whose terminator slot held a control character
    /// (below U+0020) other than NUL.
    ///
    /// The slot is read as the terminator and the text is the units before
    /// it; LibreOffice skips the display name these producers write. The
    /// ordinal is the record's byte offset in the Workbook stream; the
    /// observed value is the first stored terminator unit.
    HyperlinkStringTerminator,
    /// A `String` record (MS-XLS 2.4.268) directly followed a `Formula`
    /// that cached the number 0.0 and requested recalculation.
    ///
    /// [MS-XLS] 2.5.133 has a `String` follow only the string marker. The
    /// producers this repair covers write 0.0 as a placeholder, set the
    /// recalculation flags, and store the text result in the `String`;
    /// Excel recalculates on load and LibreOffice then shows that text. The
    /// `String`'s text is read as the cached result, on every read path. A
    /// `String` after any other numeric `Formula` stays refused. The ordinal
    /// is the `Formula` record's byte offset in the Workbook stream; the
    /// observed value is its zero-based row.
    FormulaStringMismatch,
    /// An `OBJ` record's object id (`FtCmo.id`, [MS-XLS] 2.5.143) was zero,
    /// or repeated the id of another object on the sheet, without making a
    /// comment's link to its `NOTE` ambiguous.
    ///
    /// The object reads as it stands: only a comment's id is used, to find
    /// its `NOTE`, and Excel and LibreOffice open such sheets. Two comments
    /// with one id stay refused. The ordinal is the record's byte offset in
    /// the Workbook stream; the observed value is the id.
    ObjectIdentifier,
    /// A comment's `FtNts` GUID ([MS-XLS] 2.5.164) repeated the GUID of an
    /// earlier comment on the sheet.
    ///
    /// The comment reads as it stands: the GUID only identifies the comment
    /// to later Excel versions, and LibreOffice does not read it. The
    /// ordinal is the `OBJ` record's byte offset in the Workbook stream; the
    /// observed value is the comment's object id.
    CommentGuid,
    /// A worksheet carried 256 `COLINFO` records, one more than the COLUMNS
    /// collection allows ([MS-XLS] 2.1.7.20.5 `*255ColInfo`).
    ///
    /// Read as stored: Excel writes one record per column, 256 for a sheet
    /// whose every column has its own format, and LibreOffice reads them.
    /// More than 256 records stay refused. The ordinal is the 256th
    /// record's first column; the observed value is its last column.
    ColumnInfoCount,
    /// An `Array` record's formula (MS-XLS 2.4.4) held a `PtgAttr` token of
    /// a form MS-XLS 2.5.198.29 does not define, or a space attribute where
    /// it may not stand.
    ///
    /// The token reads as a four-byte no-op, as LibreOffice skips an
    /// attribute it does not know and ignores spaces; the formula's tokens
    /// are kept as stored. The ordinal is the record's byte offset in the
    /// Workbook stream; the observed value is the number of such tokens.
    FormulaAttribute,
    /// A `Guts` record (MS-XLS 2.4.134) stored a maximum outline level of
    /// one, which encodes no level as zero does.
    ///
    /// Read as no outline level, as LibreOffice reads it. The ordinal is the
    /// record's byte offset in the Workbook stream; the observed value is
    /// the stored value.
    OutlineLevel,
    /// A worksheet's PivotTable view records (MS-XLS 2.1.7.20.6
    /// PIVOTVIEW) could not be read.
    ///
    /// The sheet's PivotTables are left out; their output cells read as
    /// stored, as Excel keeps them when it removes an unreadable PivotTable.
    /// A PivotTable resource limit stays an error. The ordinal is the byte
    /// offset of the worksheet's `BOF` in the Workbook stream; the observed
    /// value is the type of the record that could not be read, or zero when
    /// the last view is incomplete.
    PivotTableUnreadable,
    /// A `PLV` record (MS-XLS 2.4.200) stood after a record MS-XLS
    /// 2.1.7.20.4 orders it before in a sheet's window.
    ///
    /// It carries nothing this reader keeps and is passed over where it
    /// stands, as Excel and LibreOffice read it. The ordinal is the record's
    /// byte offset in the Workbook stream; the observed value is zero.
    PageLayoutViewOrder,
    /// A `Scl` record (MS-XLS 2.4.247) stood after a record MS-XLS
    /// 2.1.7.20.4 orders it before in a sheet's window.
    ///
    /// It still describes that window's zoom and is read where it stands, as
    /// Excel and LibreOffice read it; a repeated `Scl` stays refused. The
    /// ordinal is the record's byte offset in the Workbook stream; the
    /// observed value is zero.
    ZoomOrder,
    /// A `Pane` record (MS-XLS 2.4.189) stood after a record MS-XLS
    /// 2.1.7.20.4 orders it before in a sheet's window.
    ///
    /// It still describes that window's panes and is read where it stands,
    /// as Excel and LibreOffice read it; a repeated `Pane` stays refused. The
    /// ordinal is the record's byte offset in the Workbook stream; the
    /// observed value is zero.
    PaneOrder,
    /// A table (MS-XLS 2.4.110 `Feature11`) had no `List12` record naming
    /// its table style.
    ///
    /// The table reads with no style, as LibreOffice reads it; an edit that
    /// writes the table anew is refused. The ordinal is the byte offset of
    /// the worksheet's `BOF` in the Workbook stream; the observed value is
    /// the number of such tables.
    TableStyle,
    /// A `Pane` record (MS-XLS 2.4.189) split neither axis.
    ///
    /// It describes no pane and is ignored, as LibreOffice ignores it. The
    /// ordinal is the record's byte offset in the Workbook stream; the
    /// observed value is zero.
    PaneSplit,
    /// A `Note` record (MS-XLS 2.4.179) stored an empty author, where a
    /// note's author has 1 to 54 characters.
    ///
    /// The author reads as empty, as LibreOffice reads it; an edit that
    /// writes the note anew refuses it. The ordinal is the record's byte
    /// offset in the Workbook stream; the observed value is the note's row.
    NoteAuthor,
    /// A worksheet `Protect` record (MS-XLS 2.4.207) held bytes after its
    /// two-byte Boolean.
    ///
    /// The Boolean is read and the rest ignored, as LibreOffice ignores
    /// it. The ordinal is the record's byte offset in the Workbook stream;
    /// the observed value is the payload length.
    ProtectLength,
    /// A `Header` record (MS-XLS 2.4.136) stored an empty string as its
    /// two-byte count alone, without the `XLUnicodeString` option byte.
    ///
    /// The header reads as empty, as LibreOffice reads it. The ordinal is
    /// the record's byte offset in the Workbook stream; the observed value is
    /// zero.
    HeaderEmptyString,
    /// A `Footer` record (MS-XLS 2.4.124) stored an empty string as its
    /// two-byte count alone, without the `XLUnicodeString` option byte.
    ///
    /// The footer reads as empty, as LibreOffice reads it. The ordinal is
    /// the record's byte offset in the Workbook stream; the observed value is
    /// zero.
    FooterEmptyString,
    /// An `HLink` record (MS-XLS 2.4.140) had neither a moniker nor a
    /// location, so it names no target.
    ///
    /// The hyperlink, and an `HLinkTooltip` after it, are left out, as
    /// LibreOffice inserts no link for it. The ordinal is the record's byte
    /// offset in the Workbook stream; the observed value is its flags.
    HyperlinkTarget,
    /// A `Row` record (MS-XLS 2.4.221) set bit 15 of `miyRw`, the flag
    /// Excel 3.0 to 95 used for a height not changed by hand.
    ///
    /// The height is read without the bit, as LibreOffice reads it. The
    /// ordinal is the row index; the observed value is the stored `miyRw`.
    RowHeightFlag,
    /// A `DV` record (MS-XLS 2.4.117) stored a second formula its validation
    /// type and operator do not use.
    ///
    /// The second formula is left out, as Excel and LibreOffice compare
    /// against the first alone; the record's bytes are kept. The ordinal is
    /// the record's byte offset in the Workbook stream; the observed value is
    /// zero.
    ValidationSecondFormula,
    /// A `DV` record (MS-XLS 2.4.117) of the any-value type stored formulas,
    /// which that type does not use.
    ///
    /// The formulas are left out, as the rule checks nothing; LibreOffice
    /// reads the rule the same way. The record's bytes are kept. The ordinal
    /// is the record's byte offset in the Workbook stream; the observed value
    /// is zero.
    ValidationAnyValueFormula,
}

impl WorksheetDefect {
    /// The BIFF record type whose payload carried the defect.
    #[must_use]
    pub fn record_type(self) -> u16 {
        match self {
            WorksheetDefect::ZoomLevel => WINDOW2_RECORD,
            WorksheetDefect::SharedFormulaFlag => FORMULA_RECORD,
            WorksheetDefect::RowColumnSpan => ROW_RECORD,
            WorksheetDefect::HorizontalPageBreakRange
            | WorksheetDefect::HorizontalPageBreakOrder => HORIZONTAL_PAGE_BREAKS_RECORD,
            WorksheetDefect::VerticalPageBreakRange | WorksheetDefect::VerticalPageBreakOrder => {
                VERTICAL_PAGE_BREAKS_RECORD
            },
            WorksheetDefect::ScenarioSelection => SCEN_MAN_RECORD,
            WorksheetDefect::PaperSize => SETUP_RECORD,
            WorksheetDefect::GridlineColor => WINDOW2_RECORD,
            WorksheetDefect::PaneColumn => PANE_RECORD,
            WorksheetDefect::SelectionActiveCell => SELECTION_RECORD,
            WorksheetDefect::LayoutRecordOrder => GUTS_RECORD,
            WorksheetDefect::ColumnInfoOrder => COLINFO_RECORD,
            WorksheetDefect::SaveRecalcValue => SAVE_RECALC_RECORD,
            WorksheetDefect::ProtectionWithoutProtect => PROTECT_RECORD,
            WorksheetDefect::HeaderFooterTruncated => HEADER_FOOTER_RECORD,
            WorksheetDefect::HyperlinkStringTerminator => HLINK_RECORD,
            WorksheetDefect::FormulaStringMismatch => STRING_RECORD,
            WorksheetDefect::ObjectIdentifier | WorksheetDefect::CommentGuid => OBJ_RECORD,
            WorksheetDefect::ColumnInfoCount => COLINFO_RECORD,
            WorksheetDefect::FormulaAttribute => 0x0221,
            WorksheetDefect::OutlineLevel => GUTS_RECORD,
            WorksheetDefect::PivotTableUnreadable | WorksheetDefect::TableStyle => BOF_RECORD,
            WorksheetDefect::PageLayoutViewOrder => 0x088B,
            WorksheetDefect::ZoomOrder => 0x00A0,
            WorksheetDefect::PaneOrder | WorksheetDefect::PaneSplit => PANE_RECORD,
            WorksheetDefect::NoteAuthor => 0x001C,
            WorksheetDefect::ProtectLength => PROTECT_RECORD,
            WorksheetDefect::HeaderEmptyString => 0x0014,
            WorksheetDefect::FooterEmptyString => 0x0015,
            WorksheetDefect::HyperlinkTarget => HLINK_RECORD,
            WorksheetDefect::RowHeightFlag => ROW_RECORD,
            WorksheetDefect::ValidationSecondFormula
            | WorksheetDefect::ValidationAnyValueFormula => 0x01BE,
        }
    }

    /// A stable, allocation-free description of the defect class.
    #[must_use]
    pub fn description(self) -> &'static str {
        match self {
            WorksheetDefect::ZoomLevel => "WINDOW2 zoom is neither zero nor within 10..=400",
            WorksheetDefect::SharedFormulaFlag => {
                "Formula sets fShrFmla without a leading PtgExp token"
            },
            WorksheetDefect::RowColumnSpan => "ROW stores an empty cell span at column 256",
            WorksheetDefect::HorizontalPageBreakRange => {
                "Horizontal page break column range is empty or out of bounds"
            },
            WorksheetDefect::VerticalPageBreakRange => {
                "Vertical page break row range or column is out of bounds"
            },
            WorksheetDefect::HorizontalPageBreakOrder => {
                "Horizontal page breaks are unsorted or overlap"
            },
            WorksheetDefect::VerticalPageBreakOrder => {
                "Vertical page breaks are unsorted or overlap"
            },
            WorksheetDefect::ScenarioSelection => {
                "ScenMan selects a scenario outside its scenario list"
            },
            WorksheetDefect::PaperSize => "Setup paper size is a reserved identifier",
            WorksheetDefect::GridlineColor => {
                "WINDOW2 gridline color and default-color flag disagree"
            },
            WorksheetDefect::PaneColumn => "PANE right-pane column exceeds 255",
            WorksheetDefect::SelectionActiveCell => {
                "SELECTION active cell lies outside its active range"
            },
            WorksheetDefect::LayoutRecordOrder => "Worksheet layout record is out of BIFF8 order",
            WorksheetDefect::ColumnInfoOrder => {
                "COLINFO stands outside the DefColWidth COLUMNS collection"
            },
            WorksheetDefect::SaveRecalcValue => "CalcSaveRecalc is neither 0 nor 1",
            WorksheetDefect::ProtectionWithoutProtect => {
                "Sheet protection details exist without Protect"
            },
            WorksheetDefect::HeaderFooterTruncated => "HeaderFooter is shorter than its fixed part",
            WorksheetDefect::HyperlinkStringTerminator => {
                "HLink string terminator is a control character other than NUL"
            },
            WorksheetDefect::FormulaStringMismatch => {
                "String record follows a Formula recalculation placeholder"
            },
            WorksheetDefect::ObjectIdentifier => "OBJ object id is zero or repeated",
            WorksheetDefect::CommentGuid => "comment FtNts GUID repeats an earlier comment's",
            WorksheetDefect::ColumnInfoCount => {
                "worksheet has 256 COLINFO records, one more than allowed"
            },
            WorksheetDefect::FormulaAttribute => {
                "Array formula holds a PtgAttr form read as a no-op"
            },
            WorksheetDefect::OutlineLevel => "Guts stores an outline level of one",
            WorksheetDefect::PivotTableUnreadable => {
                "a worksheet's PivotTable views cannot be read"
            },
            WorksheetDefect::PageLayoutViewOrder => "PLV is out of order in a sheet window",
            WorksheetDefect::ZoomOrder => "Scl is out of order in a sheet window",
            WorksheetDefect::PaneOrder => "Pane is out of order in a sheet window",
            WorksheetDefect::TableStyle => "a table has no List12 table style",
            WorksheetDefect::PaneSplit => "Pane splits neither axis",
            WorksheetDefect::NoteAuthor => "Note stores an empty author",
            WorksheetDefect::ProtectLength => "Protect record holds bytes after its Boolean",
            WorksheetDefect::HeaderEmptyString => {
                "Header stores an empty string as its count alone"
            },
            WorksheetDefect::FooterEmptyString => {
                "Footer stores an empty string as its count alone"
            },
            WorksheetDefect::HyperlinkTarget => "HLink names neither a moniker nor a location",
            WorksheetDefect::RowHeightFlag => {
                "Row height sets the bit Excel 95 used for a default height"
            },
            WorksheetDefect::ValidationSecondFormula => {
                "DV stores a second formula its operator does not use"
            },
            WorksheetDefect::ValidationAnyValueFormula => {
                "DV of the any-value type stores formulas"
            },
        }
    }
}

/// `WINDOW2` (MS-XLS 2.4.346).
const WINDOW2_RECORD: u16 = 0x023E;
/// `Formula` (MS-XLS 2.4.127).
const FORMULA_RECORD: u16 = 0x0006;
/// `Row` (MS-XLS 2.4.221).
const ROW_RECORD: u16 = 0x0208;
/// `HorizontalPageBreaks` (MS-XLS 2.4.142).
const HORIZONTAL_PAGE_BREAKS_RECORD: u16 = 0x001B;
/// `VerticalPageBreaks` (MS-XLS 2.4.343).
const VERTICAL_PAGE_BREAKS_RECORD: u16 = 0x001A;
/// `ScenMan` (MS-XLS 2.4.246).
const SCEN_MAN_RECORD: u16 = 0x00AE;
/// `Setup` (MS-XLS 2.4.257).
const SETUP_RECORD: u16 = 0x00A1;
/// `Pane` (MS-XLS 2.4.189).
const PANE_RECORD: u16 = 0x0041;
const BOF_RECORD: u16 = 0x0809;
/// `Selection` (MS-XLS 2.4.248).
const SELECTION_RECORD: u16 = 0x001D;
/// `Guts` (MS-XLS 2.4.134), the first worksheet layout record.
const GUTS_RECORD: u16 = 0x0080;
/// `ColInfo` (MS-XLS 2.4.53).
const COLINFO_RECORD: u16 = 0x007D;
/// `CalcSaveRecalc` (MS-XLS 2.4.37).
const SAVE_RECALC_RECORD: u16 = 0x005F;
/// `Protect` (MS-XLS 2.4.207), the record the sheet lacked.
const PROTECT_RECORD: u16 = 0x0012;
/// `HeaderFooter` (MS-XLS 2.4.137).
const HEADER_FOOTER_RECORD: u16 = 0x089C;
/// `HLink` (MS-XLS 2.4.140).
const HLINK_RECORD: u16 = 0x01B8;
/// `String` (MS-XLS 2.4.268).
const STRING_RECORD: u16 = 0x0207;

/// The class of workbook-globals defect the reader repairs the way Excel,
/// LibreOffice and Apache POI repair it.
///
/// Repaired and recorded under every [`Leniency`] variant. Each class is
/// workbook metadata — protection, calculation, view or environment state —
/// that `[MS-XLS]` constrains as a producer obligation and that no cell,
/// formula or string depends on; the record bytes are kept. Unless a
/// variant says otherwise, the ordinal is the byte offset of the carrying
/// record within the Workbook stream.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum WorkbookDefect {
    /// Excel chart ShtProps ([MS-XLS] 2.4.261) supplied all three meaningful
    /// bytes and omitted its final reserved zero byte. The ordinal is the
    /// Workbook stream offset and the observed value is the payload length.
    ChartPropertiesPadding,
    /// The shared-string table (MS-XLS 2.4.265) declared fewer references
    /// than stored entries. All entries are readable and retain their indices.
    /// The ordinal is zero and the observed value is the declared `cstTotal`.
    SharedStringReferenceCount,
    /// A `Prot4Rev` record (MS-XLS 2.4.205) had no `Prot4RevPass`.
    ///
    /// The revision password reads as absent (a zero verifier), the value
    /// `Prot4RevPass` stores for an unprotected revision log. The observed
    /// value is the `Prot4Rev` flag.
    RevisionPasswordMissing,
    /// A `RecalcId` record (MS-XLS 2.4.215) stored the wrong record type in
    /// its header or a nonzero reserved field.
    ///
    /// The header is ignored and `dwBuild` read as stored. The observed
    /// value is the stored header type.
    RecalcIdHeader,
    /// A `BookBool` record (MS-XLS 2.4.22) set `fEnvelopeVisible` or
    /// `fEnvelopeInitDone` without `fHasEnvelope`.
    ///
    /// The two envelope flags are cleared: without an envelope they describe
    /// nothing. The observed value is the stored flag word.
    BookBoolEnvelope,
    /// The `RRTabId` record (MS-XLS 2.4.241) was missing, repeated an
    /// identifier, stored the 0xFFFF sentinel, or disagreed with the number
    /// of `BoundSheet8` records.
    ///
    /// The sheet identifiers are read as `1..=n` in sheet order, the
    /// identifiers a new workbook carries. The ordinal is the record's byte
    /// offset, or zero when it is missing; the observed value is the number
    /// of identifiers stored.
    SheetIdentifiers,
    /// A `Window1` record (MS-XLS 2.4.345) stored a zero or negative window
    /// width or height.
    ///
    /// The extent is read as one twip, the smallest valid extent. The
    /// observed value is the stored extent's bit pattern.
    WindowSize,
    /// A workbook environment record (`Template`, `DSF`, `Excel9File`,
    /// `Backup`, `HideObj`, `RefreshAll`, `BookBool`, `UsesELFs` or
    /// `Country`) appeared before one MS-XLS 2.1.7.20.3 orders ahead of it.
    ///
    /// Each record is an independent setting and is read where it stands.
    /// The observed value is the out-of-order record's type.
    EnvironmentOrder,
    /// A `WebPub` record (MS-XLS 2.4.344), in the globals or a worksheet,
    /// stored its strings without the pad bytes MS-XLS 2.5.278 requires, as
    /// versions of this crate before the pad was written did.
    ///
    /// The strings are read without the pads when the record's `cb` covers
    /// its whole tail, `unused3` is zero, the unpadded strings end exactly
    /// before `unused3`, and the padded reading does not end there with zero
    /// pads. Every record those versions wrote reads exactly. A padded record
    /// whose pads are not all zero and which carries a nonempty `frtRgb`
    /// can have the same bytes and is then read unpadded too; Excel writes
    /// neither shape. An edit writes the record anew with its pads. The
    /// ordinal is the record's byte offset in the Workbook stream; the
    /// observed value is zero.
    WebPubStringPadding,
    /// A `DXF` record (MS-XLS 2.4.78) followed the `STYLES` or `TABLESTYLES`
    /// collection MS-XLS 2.1.7.20.3 orders it before.
    ///
    /// The format is still the next differential format by position, as
    /// Excel and LibreOffice read it. The ordinal is the record's byte offset
    /// in the Workbook stream; the observed value is its zero-based
    /// differential-format index.
    DifferentialFormatOrder,
    /// A `Lbl` record (MS-XLS 2.4.150) that is not a command macro stored a
    /// shortcut key (`chKey`).
    ///
    /// The key does nothing for such a name and reads as none, as Excel and
    /// LibreOffice ignore it. The ordinal is the record's byte offset in the
    /// Workbook stream; the observed value is the stored key.
    DefinedNameShortcut,
    /// The primary `Window1` (MS-XLS 2.4.345) named an active sheet its
    /// `Window2` does not select, or a selected sheet count (`ctabSel`)
    /// that disagrees with the sheets' `Window2` records.
    ///
    /// Both are view state Excel and LibreOffice re-derive: the active sheet
    /// stays active and the count is taken from the `Window2` records. The
    /// ordinal is zero; the observed value is the active sheet index or the
    /// stored count.
    SheetSelection,
    /// A PivotCache storage stream (MS-XLS 2.1.7.2) could not be read, or a
    /// PivotTable view did not match its cache.
    ///
    /// Omit the unreadable cache and its dependent views, or a view with an
    /// invalid link. Its output cells read as stored. The ordinal is the
    /// cache stream ID when known. The observed value is the record type
    /// the failure names, or zero. Container errors and resource limits stay errors.
    PivotCacheUnreadable,
    /// The complete PivotCache stream lacks its final EOF ([MS-XLS] 2.1.7.12).
    /// Use the end of the independent OLE stream after validating the directory
    /// and all declared saved rows. The ordinal is the stream ID and the
    /// observed value is zero.
    PivotCacheEofMissing,
    /// The SXDB declares saved, invalid cache rows ([MS-XLS] 2.4.275),
    /// but the complete cache field directory is followed immediately by EOF.
    /// Treat the cache as unsaved so the worksheet source can refresh it,
    /// as Calc does. The ordinal is the stream ID and the observed value is
    /// the declared row count.
    PivotCacheRecordsMissing,
    /// A user-defined `Lbl` record (MS-XLS 2.4.150) had an empty name or a
    /// name containing NUL.
    ///
    /// Formulas refer to a name by its index, so the name keeps its place
    /// and reads as stored; an edit that writes it anew refuses it. The
    /// ordinal is the record's byte offset in the Workbook stream; the
    /// observed value is the name's length in characters.
    DefinedNameText,
    /// A `BookExt` record (MS-XLS 2.4.23) did not frame as one (its
    /// `FrtHeader` named another record, or its size was wrong).
    ///
    /// The record only carries workbook option flags; it is left out, as
    /// LibreOffice ignores it, and its bytes are kept. The ordinal is the
    /// record's byte offset in the Workbook stream; the observed value is
    /// zero.
    BookExtUnreadable,
    /// A `SupBook` record (MS-XLS 2.4.271) named an external sheet with more
    /// than the 31 characters a BIFF8 sheet name holds.
    ///
    /// Excel writes such names for some links; the name is read as stored,
    /// as LibreOffice reads it. The ordinal is the record's byte offset in
    /// the Workbook stream; the observed value is the longest name's length.
    ExternalSheetName,
    /// An `ExternSheet` XTI (MS-XLS 2.5.172) gave an add-in, same-sheet or
    /// DDE/OLE link the sheet scope -1/-1, where such a link takes -2/-2.
    ///
    /// The link names no sheets, so the scope reads as -2/-2; LibreOffice
    /// ignores it. The ordinal is the XTI's index; the observed value is its
    /// supporting-book index.
    UnscopedLinkSheetScope,
    /// The workbook is encrypted (MS-XLS 2.4.117 `FilePass`) with Excel's
    /// default password, [`crate::EXCEL_DEFAULT_PASSWORD`], which Excel
    /// applies to a workbook protected without a password to open.
    ///
    /// It was decrypted with that password. The ordinal and the observed
    /// value are zero.
    DefaultPassword,
}

impl WorkbookDefect {
    /// The BIFF record type whose payload carried the defect, or `None`
    /// when the carrying record varies per occurrence (the observed value
    /// then names it).
    #[must_use]
    pub fn record_type(self) -> Option<u16> {
        match self {
            Self::ChartPropertiesPadding => Some(0x1044),
            WorkbookDefect::SharedStringReferenceCount => Some(SST_RECORD),
            WorkbookDefect::RevisionPasswordMissing => Some(PROT4REV_RECORD),
            WorkbookDefect::RecalcIdHeader => Some(RECALC_ID_RECORD),
            WorkbookDefect::BookBoolEnvelope => Some(BOOK_BOOL_RECORD),
            WorkbookDefect::SheetIdentifiers => Some(RR_TAB_ID_RECORD),
            WorkbookDefect::WindowSize => Some(WINDOW1_RECORD),
            WorkbookDefect::EnvironmentOrder => None,
            WorkbookDefect::WebPubStringPadding => Some(WEB_PUB_RECORD),
            WorkbookDefect::DifferentialFormatOrder => Some(0x088D),
            WorkbookDefect::DefinedNameShortcut => Some(0x0018),
            WorkbookDefect::SheetSelection => Some(WINDOW1_RECORD),
            WorkbookDefect::PivotCacheUnreadable => None,
            WorkbookDefect::PivotCacheEofMissing => Some(0x000a),
            WorkbookDefect::PivotCacheRecordsMissing => Some(0x00c6),
            WorkbookDefect::DefinedNameText => Some(0x0018),
            WorkbookDefect::BookExtUnreadable => Some(0x0863),
            WorkbookDefect::ExternalSheetName => Some(0x01AE),
            WorkbookDefect::UnscopedLinkSheetScope => Some(0x0017),
            WorkbookDefect::DefaultPassword => Some(0x002F),
        }
    }

    /// A stable, allocation-free description of the defect class.
    #[must_use]
    pub fn description(self) -> &'static str {
        match self {
            Self::ChartPropertiesPadding => "chart sheet properties omit the final reserved byte",
            WorkbookDefect::SharedStringReferenceCount => {
                "SST declares fewer references than stored entries"
            },
            WorkbookDefect::RevisionPasswordMissing => "Prot4Rev has no Prot4RevPass",
            WorkbookDefect::RecalcIdHeader => {
                "RecalcId header type is wrong or its reserved field is nonzero"
            },
            WorkbookDefect::BookBoolEnvelope => "BookBool sets envelope state without fHasEnvelope",
            WorkbookDefect::SheetIdentifiers => {
                "RRTabId is missing, repeats an identifier, or disagrees with the sheets"
            },
            WorkbookDefect::WindowSize => "Window1 width or height is not positive",
            WorkbookDefect::EnvironmentOrder => "Workbook environment record is out of BIFF8 order",
            WorkbookDefect::WebPubStringPadding => "WebPub strings lack their pad bytes",
            WorkbookDefect::DifferentialFormatOrder => {
                "DXF follows the STYLES or TABLESTYLES collection"
            },
            WorkbookDefect::DefinedNameShortcut => {
                "Lbl that is not a command macro has a shortcut key"
            },
            WorkbookDefect::SheetSelection => {
                "Window1 active sheet or selected count disagrees with Window2"
            },
            WorkbookDefect::PivotCacheEofMissing => {
                "a complete PivotCache stream lacks its final EOF"
            },
            WorkbookDefect::PivotCacheRecordsMissing => {
                "SXDB marks missing invalid cache rows as saved"
            },
            WorkbookDefect::PivotCacheUnreadable => {
                "a PivotCache cannot be read or a PivotTable does not match it"
            },
            WorkbookDefect::DefinedNameText => "user-defined Lbl name is empty or contains NUL",
            WorkbookDefect::BookExtUnreadable => "BookExt does not frame as a BookExt record",
            WorkbookDefect::ExternalSheetName => {
                "SupBook names an external sheet longer than 31 characters"
            },
            WorkbookDefect::UnscopedLinkSheetScope => {
                "XTI gives a link without sheets a -1/-1 sheet scope"
            },
            WorkbookDefect::DefaultPassword => {
                "workbook is encrypted with Excel's default password"
            },
        }
    }
}

/// `Prot4Rev` (MS-XLS 2.4.205).
const PROT4REV_RECORD: u16 = 0x01AF;
/// `RecalcId` (MS-XLS 2.4.215).
const RECALC_ID_RECORD: u16 = 0x01C1;
/// `BookBool` (MS-XLS 2.4.22).
const BOOK_BOOL_RECORD: u16 = 0x00DA;
/// `RRTabId` (MS-XLS 2.4.241).
const RR_TAB_ID_RECORD: u16 = 0x013D;
/// `Window1` (MS-XLS 2.4.345).
const WINDOW1_RECORD: u16 = 0x003D;
/// `Obj` (MS-XLS 2.4.181).
const OBJ_RECORD: u16 = 0x005D;
/// `WebPub` (MS-XLS 2.4.344).
const WEB_PUB_RECORD: u16 = 0x0801;

/// One class of defect repaired while a workbook was read.
///
/// This enumeration is closed by design: it is the exhaustive contract of what
/// a read may change about a workbook. Every class except the opt-in ones is
/// an Excel-compatible repair applied under every [`Leniency`] variant; the
/// [`Defect::Formatting`] classes [`FormattingDefect::applies_by_default`]
/// excludes require [`Leniency::TolerateFormattingDefects`] and
/// [`Defect::SheetName`] classes
/// [`Leniency::TolerateSheetNameDefects`] (either is implied by
/// [`Leniency::TolerateAllDefects`]).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum Defect {
    /// A cosmetic formatting defect repaired by the opt-in [`Leniency`]
    /// variant.
    Formatting(FormattingDefect),
    /// A cell-format defect repaired the way Excel repairs it.
    CellFormat(CellFormatDefect),
    /// A text-encoding defect repaired the way Excel repairs it.
    Encoding(EncodingDefect),
    /// A `Palette` defect repaired the way Excel repairs it.
    Palette(PaletteDefect),
    /// A `BoundSheet8` defect repaired the way Excel repairs it.
    Sheet(SheetDefect),
    /// A shared-string defect repaired the way Excel repairs it.
    SharedString(SharedStringDefect),
    /// A worksheet-name defect repaired by the opt-in [`Leniency`] variant.
    SheetName(SheetNameDefect),
    /// A worksheet-record defect repaired the way Excel repairs it.
    Worksheet(WorksheetDefect),
    /// A workbook-globals defect repaired the way Excel repairs it.
    Workbook(WorkbookDefect),
    /// A compound-file (CFB) repair the container reader applied while the
    /// workbook's OLE file was opened; see [`litchi_cfb::Defect`] for the
    /// closed set of container repairs and their substitutions. Applied under
    /// every [`Leniency`] variant.
    Container(litchi_cfb::Defect),
    /// A property-set repair the metadata reader applied while the
    /// workbook's `\u{5}SummaryInformation` or
    /// `\u{5}DocumentSummaryInformation` stream was read by the eager
    /// [`crate::raw::Reader`] open (the source-backed owner reads neither); see
    /// [`litchi_ole_common::leniency::Defect`] for the closed set of
    /// property-set repairs and their substitutions. Applied under every
    /// [`Leniency`] variant.
    PropertySet(litchi_ole_common::leniency::Defect),
    /// Excel 5.0/95 content the [`crate::biff5`] reader did not carry into
    /// the workbook model; see [`crate::biff5::Defect`]. Applied under every
    /// [`Leniency`] variant.
    Biff5(crate::biff5::Defect),
    /// Excel 4.0 content the [`crate::biff4`] reader did not carry into the
    /// workbook model; see [`crate::biff4::Defect`]. Applied under every
    /// [`Leniency`] variant.
    Biff4(crate::biff4::Defect),
}

impl Defect {
    /// The BIFF record type whose payload carried the defect.
    ///
    /// `None` for [`CellFormatDefect::XfReference`], whose carrying record
    /// varies per occurrence: any cell record, `ROW` (0x0208), or `COLINFO`
    /// (0x007D), and for [`Defect::Container`] and [`Defect::PropertySet`],
    /// which no BIFF record carries. A [`Defect::Biff5`] or [`Defect::Biff4`]
    /// entry names a record of the older grammar, or `None` (see
    /// [`crate::biff5::Defect::record_type`]).
    #[must_use]
    pub fn record_type(self) -> Option<u16> {
        match self {
            Defect::Formatting(defect) => Some(defect.record_type()),
            Defect::CellFormat(defect) => defect.record_type(),
            Defect::Encoding(defect) => defect.record_type(),
            Defect::Palette(defect) => Some(defect.record_type()),
            Defect::Sheet(defect) => Some(defect.record_type()),
            Defect::SharedString(defect) => Some(defect.record_type()),
            Defect::SheetName(defect) => Some(defect.record_type()),
            Defect::Worksheet(defect) => Some(defect.record_type()),
            Defect::Workbook(defect) => defect.record_type(),
            Defect::Biff5(defect) => defect.record_type(),
            Defect::Biff4(defect) => defect.record_type(),
            Defect::Container(_) | Defect::PropertySet(_) => None,
        }
    }

    /// A stable, allocation-free description of the defect class.
    #[must_use]
    pub fn description(self) -> &'static str {
        match self {
            Defect::Formatting(defect) => defect.description(),
            Defect::CellFormat(defect) => defect.description(),
            Defect::Encoding(defect) => defect.description(),
            Defect::Palette(defect) => defect.description(),
            Defect::Sheet(defect) => defect.description(),
            Defect::SharedString(defect) => defect.description(),
            Defect::SheetName(defect) => defect.description(),
            Defect::Worksheet(defect) => defect.description(),
            Defect::Workbook(defect) => defect.description(),
            Defect::Container(defect) => defect.repair(),
            Defect::PropertySet(defect) => defect.repair(),
            Defect::Biff5(defect) => defect.description(),
            Defect::Biff4(defect) => defect.description(),
        }
    }
}

impl From<FormattingDefect> for Defect {
    fn from(defect: FormattingDefect) -> Self {
        Self::Formatting(defect)
    }
}

impl From<CellFormatDefect> for Defect {
    fn from(defect: CellFormatDefect) -> Self {
        Self::CellFormat(defect)
    }
}

impl From<WorksheetDefect> for Defect {
    fn from(defect: WorksheetDefect) -> Self {
        Self::Worksheet(defect)
    }
}

impl From<WorkbookDefect> for Defect {
    fn from(defect: WorkbookDefect) -> Self {
        Self::Workbook(defect)
    }
}

impl From<SheetNameDefect> for Defect {
    fn from(defect: SheetNameDefect) -> Self {
        Self::SheetName(defect)
    }
}

impl From<SharedStringDefect> for Defect {
    fn from(defect: SharedStringDefect) -> Self {
        Self::SharedString(defect)
    }
}

impl From<SheetDefect> for Defect {
    fn from(defect: SheetDefect) -> Self {
        Self::Sheet(defect)
    }
}

impl From<PaletteDefect> for Defect {
    fn from(defect: PaletteDefect) -> Self {
        Self::Palette(defect)
    }
}

impl From<EncodingDefect> for Defect {
    fn from(defect: EncodingDefect) -> Self {
        Self::Encoding(defect)
    }
}

impl From<litchi_cfb::Defect> for Defect {
    fn from(defect: litchi_cfb::Defect) -> Self {
        Self::Container(defect)
    }
}

impl From<litchi_ole_common::leniency::Defect> for Defect {
    fn from(defect: litchi_ole_common::leniency::Defect) -> Self {
        Self::PropertySet(defect)
    }
}

/// One repaired defect, located within the workbook that carried it.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct ToleratedDefect {
    defect: Defect,
    ordinal: u32,
    observed: u32,
}

impl ToleratedDefect {
    /// The class of defect that was repaired.
    #[must_use]
    pub fn defect(&self) -> Defect {
        self.defect
    }

    /// Where the defect was found.
    ///
    /// For every `Font*` [`FormattingDefect`] except
    /// [`FormattingDefect::FontCount`] this is the font's logical index; for
    /// [`FormattingDefect::FontCount`] it is the number of fonts read.
    /// For [`FormattingDefect::AlignmentJustifyLastLine`] it is the `XF`
    /// index. For [`FormattingDefect::FormatStringOverrun`] it is the
    /// zero-based ordinal of the `Format` record among the `Format` records
    /// parsed so far. For [`FormattingDefect::ExtendedFormatCountMismatch`]
    /// it is the number of `XF` records that were actually parsed. For
    /// [`CellFormatDefect::XfReference`] it is the zero-based row of the
    /// cell or `ROW` record, or the first column of the `COLINFO` record.
    /// For [`CellFormatDefect::DxfNumberFormatReference`] it is the `DXF`
    /// index, for [`CellFormatDefect::FormatIdentifier`] the `Format`
    /// record's ordinal, and for [`CellFormatDefect::XfcrcReserved`] and
    /// [`CellFormatDefect::XfcrcCount`] the `XFCRC` record's byte offset in
    /// the Workbook stream. For [`CellFormatDefect::XfExtReference`] it is the
    /// extended XF index. For the other [`CellFormatDefect`] classes it is
    /// the `XF` index.
    /// For [`EncodingDefect::UnsupportedCodePage`] it is the byte offset of
    /// the `CODEPAGE` record within the Workbook stream. For
    /// [`EncodingDefect::LabelSurrogate`] it is the cell's zero-based row; for
    /// [`EncodingDefect::FontNameSurrogate`] the font's logical index. For
    /// every [`SharedStringDefect`] it is the zero-based shared-string index.
    /// For every [`SheetNameDefect`] and [`SheetDefect`] it is the zero-based workbook sheet index of the
    /// `BoundSheet8` record. For every [`PaletteDefect`] it is the byte
    /// offset of the `Palette` record within the Workbook stream. For
    /// [`WorksheetDefect::ZoomLevel`] it is the byte offset of the `WINDOW2`
    /// record within the Workbook stream, and for
    /// [`WorksheetDefect::SharedFormulaFlag`] the cell's zero-based row. For
    /// every other [`WorksheetDefect`] and every [`WorkbookDefect`] it is
    /// documented on the variant. For a
    /// [`Defect::Container`] it is the compound-file context (a directory
    /// SID, sector index, or header field value — see
    /// [`litchi_cfb::ToleratedDefect::context`]). For a
    /// [`Defect::PropertySet`] it is the property-set context (a property
    /// identifier, stored field value, or section index — see
    /// [`litchi_ole_common::leniency::ToleratedDefect::context`]).
    #[must_use]
    pub fn ordinal(&self) -> u32 {
        self.ordinal
    }

    /// The offending value read from the file.
    ///
    /// For [`FormattingDefect::FontFamily`] this is the out-of-range
    /// `bFamily` byte; for the other scalar `Font*` classes it is likewise the
    /// raw field value, for [`FormattingDefect::FontNameLength`] the declared
    /// `cch`, for [`FormattingDefect::FontCount`] the number of fonts read,
    /// and zero for [`FormattingDefect::FontNameNul`]. For [`FormattingDefect::AlignmentJustifyLastLine`] it
    /// is the `alcH` value that accompanied the flag. For
    /// [`FormattingDefect::ExtendedFormatCountMismatch`] it is the declared
    /// `cxfs`. For [`FormattingDefect::FormatStringOverrun`] it is the
    /// declared `cch`. For [`FormattingDefect::FontNameEmpty`] it is always
    /// zero, since the defect *is* the value. For
    /// [`CellFormatDefect::XfReference`] it is the `ixfe` the record carried.
    /// For the alignment, border-style, fill-pattern, and color-index
    /// [`CellFormatDefect`] classes it is the raw field value (the whole
    /// indentation byte for [`CellFormatDefect::AlignmentReservedBit`]); for
    /// [`CellFormatDefect::DiagonalBorder`] it is the stored flags and style
    /// packed as `fDgDown | fDgUp << 1 | dgDiag << 2`. For the number-format,
    /// identifier, and font-reference classes it is the raw identifier or
    /// index; for [`CellFormatDefect::StylePrefix`] the XF's flags word; for
    /// [`CellFormatDefect::XfcrcReserved`] the number of nonzero reserved
    /// bytes (zero when only the header type was wrong); for
    /// [`CellFormatDefect::XfcrcCount`] the declared `cxfs`; for
    /// [`CellFormatDefect::ParentStyle`] the stored `ixfParent`; for
    /// [`CellFormatDefect::XfExtReference`] the number of XF records.
    /// For [`EncodingDefect::UnsupportedCodePage`] it is the raw `cv` code
    /// page identifier; for [`EncodingDefect::LabelSurrogate`] the cell's
    /// zero-based column; for [`EncodingDefect::FontNameSurrogate`],
    /// [`SharedStringDefect::UnpairedSurrogate`], and
    /// [`SharedStringDefect::PhoneticSurrogate`] the first unpaired surrogate
    /// code unit. For [`SharedStringDefect::FormattingRun`] it is the dropped
    /// run's first character index; for [`SharedStringDefect::PhoneticRun`]
    /// the zero-based index of the dropped run, or the run count when an
    /// overrun dropped every run. For [`SheetNameDefect::TooLong`] it is the name's
    /// length in UTF-16 code units; for [`SheetNameDefect::ForbiddenCharacter`]
    /// the first forbidden character's scalar value; for
    /// [`SheetNameDefect::EdgeApostrophe`] the apostrophe (0x27); for
    /// [`SheetNameDefect::Duplicate`] the sheet index of the earlier sheet it
    /// repeats; and zero for [`SheetNameDefect::Empty`]. For
    /// [`PaletteDefect::ReservedByte`] it is the number of entries whose
    /// reserved byte was nonzero; for [`PaletteDefect::ColorCount`] the
    /// declared `ccv`; for [`PaletteDefect::Duplicate`] the one-based count
    /// of `Palette` records seen so far. For [`SheetDefect::ReservedNameFlags`]
    /// it is the `stName` option byte, for [`SheetDefect::Visibility`] the
    /// `hsState` byte, for [`SheetDefect::SheetType`] the `dt` byte, and for
    /// [`SheetDefect::TrailingBytes`] the number of bytes ignored. For
    /// [`WorksheetDefect::ZoomLevel`] it is the raw zoom field and for
    /// [`WorksheetDefect::SharedFormulaFlag`] the cell's zero-based column.
    /// For every other [`WorksheetDefect`] and every [`WorkbookDefect`] it is
    /// documented on the variant. For a
    /// [`Defect::Container`] or [`Defect::PropertySet`] it is always zero;
    /// the substrate's context is the [`Self::ordinal`].
    #[must_use]
    pub fn observed(&self) -> u32 {
        self.observed
    }

    /// The BIFF record type whose payload carried the defect.
    ///
    /// `None` when the carrying record type varies per occurrence; see
    /// [`Defect::record_type`].
    #[must_use]
    pub fn record_type(&self) -> Option<u16> {
        self.defect.record_type()
    }
}

/// Everything a read repaired, in the order the defects were found.
///
/// An empty report means the workbook conformed and no substitution was made.
/// After a [`Leniency::Strict`] read the report can still list the
/// Excel-compatible repairs Excel itself applies; it never lists the opt-in
/// [`Defect::Formatting`] or [`Defect::SheetName`] repairs.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct ToleranceReport {
    defects: Vec<ToleratedDefect>,
    unrecorded: u32,
}

impl ToleranceReport {
    /// Whether the workbook parsed without any repair.
    #[must_use]
    pub fn is_clean(&self) -> bool {
        self.defects.is_empty() && self.unrecorded == 0
    }

    /// The individually recorded defects, in discovery order.
    ///
    /// At most [`ToleranceReport::RECORD_LIMIT`] entries; any excess is
    /// reported by [`ToleranceReport::unrecorded`].
    #[must_use]
    pub fn defects(&self) -> &[ToleratedDefect] {
        &self.defects
    }

    /// Defects that were repaired but not individually stored.
    ///
    /// Non-zero only for workbooks with more than
    /// [`ToleranceReport::RECORD_LIMIT`] defects, where storing every one
    /// would let the file dictate unbounded memory use.
    #[must_use]
    pub fn unrecorded(&self) -> u32 {
        self.unrecorded
    }

    /// Total number of repairs, including those not individually stored.
    #[must_use]
    pub fn total(&self) -> u64 {
        self.defects.len() as u64 + u64::from(self.unrecorded)
    }

    /// How many recorded defects belong to `defect`.
    ///
    /// Counts only individually recorded entries; compare
    /// [`ToleranceReport::unrecorded`] before treating a zero as absence.
    #[must_use]
    pub fn count(&self, defect: impl Into<Defect>) -> usize {
        let defect = defect.into();
        self.defects
            .iter()
            .filter(|entry| entry.defect == defect)
            .count()
    }

    /// The maximum number of individually recorded defects.
    pub const RECORD_LIMIT: usize = MAX_RECORDED_DEFECTS;

    /// Append every repair `other` holds, in order, after this report's own.
    pub(crate) fn absorb(&mut self, other: ToleranceReport) {
        for entry in other.defects {
            self.record(entry.defect, entry.ordinal, entry.observed);
        }
        self.unrecorded = self.unrecorded.saturating_add(other.unrecorded);
    }

    /// Merge the repairs the compound-file reader applied while opening the
    /// workbook's container, as [`Defect::Container`] entries in discovery
    /// order. The container's own overflow count joins this report's
    /// unrecorded count.
    pub(crate) fn append_container(&mut self, container: &litchi_cfb::ToleranceReport) {
        for tolerated in container.defects() {
            self.record(Defect::Container(tolerated.defect), tolerated.context, 0);
        }
        self.unrecorded = self.unrecorded.saturating_add(container.unrecorded());
    }

    /// Merge the repairs the property-set reader applies to the workbook's
    /// metadata streams, as [`Defect::PropertySet`] entries in discovery
    /// order, each stream's overflow count joining this report's.
    ///
    /// `read` parses one stream by path. A stream that is not a readable
    /// property set is read as absent and recorded as
    /// [`litchi_ole_common::leniency::StreamDefect::UnreadableSummaryInformation`]
    /// or [`litchi_ole_common::leniency::StreamDefect::UnreadableDocumentSummaryInformation`]
    /// (context 0); an absent stream, or one the container cannot read,
    /// records nothing. Neither fails the open: no workbook content depends
    /// on the metadata.
    ///
    /// The eager [`Reader`](crate::raw::Reader) open does this itself. A
    /// [`SourceBackedWorkbook`](crate::SourceBackedWorkbook) never reads the
    /// metadata streams, so a caller that reads them alongside it (the
    /// `litchi` facade does) folds their repairs in with this method, for
    /// example `report.append_property_sets(|path| cfb.property_set_stream(path))`.
    pub fn append_property_sets(
        &mut self,
        mut read: impl FnMut(
            &[&str],
        ) -> std::result::Result<
            litchi_ole_common::property_set::Stream,
            litchi_ole_common::Error,
        >,
    ) {
        for (name, unreadable) in PROPERTY_SET_STREAMS {
            let stream = match read(&[name]) {
                Ok(stream) => stream,
                // A stream that is not a property set at all carries no
                // metadata; it is read as absent, and that is recorded.
                Err(litchi_ole_common::Error::Cfb(litchi_cfb::OleError::InvalidFormat(_))) => {
                    self.record(
                        Defect::PropertySet(litchi_ole_common::leniency::Defect::Stream(
                            unreadable,
                        )),
                        0,
                        0,
                    );
                    continue;
                },
                Err(_) => continue,
            };
            let parsed = stream.tolerance_report();
            for tolerated in parsed.defects() {
                self.record(Defect::PropertySet(tolerated.defect), tolerated.context, 0);
            }
            self.unrecorded = self.unrecorded.saturating_add(parsed.unrecorded());
        }
    }

    /// Record one repair, saturating at [`MAX_RECORDED_DEFECTS`] stored
    /// entries; the excess is counted in [`ToleranceReport::unrecorded`].
    pub(crate) fn record(&mut self, defect: impl Into<Defect>, ordinal: u32, observed: u32) {
        if self.defects.len() < MAX_RECORDED_DEFECTS {
            self.defects.push(ToleratedDefect {
                defect: defect.into(),
                ordinal,
                observed,
            });
        } else {
            self.unrecorded = self.unrecorded.saturating_add(1);
        }
    }
}

/// The repairs one record's parse may record: the report under construction
/// and the record's byte offset within the Workbook stream, the ordinal a
/// record-level repair carries.
pub(crate) struct RecordRepairs<'a> {
    report: &'a mut ToleranceReport,
    offset: u32,
}

impl<'a> RecordRepairs<'a> {
    /// Repairs of the record at `offset`, recorded into `report`.
    pub(crate) fn new(report: &'a mut ToleranceReport, offset: u64) -> Self {
        Self {
            report,
            offset: u32::try_from(offset).unwrap_or(u32::MAX),
        }
    }

    /// The carrying record's byte offset, saturated to `u32`.
    pub(crate) fn offset(&self) -> u32 {
        self.offset
    }

    /// Record one repair of the carrying record.
    pub(crate) fn record(&mut self, defect: impl Into<Defect>, observed: u32) {
        self.report.record(defect, self.offset, observed);
    }
}

/// Reader-side policy holder that decides and records each opt-in repair.
///
/// Parsers call [`ToleranceLog::tolerate`] at the exact point they would
/// otherwise have returned an error, and continue with the documented
/// substitute value only when it returns `Ok`. Repairs that Excel itself
/// applies bypass the policy decision and go straight to
/// [`ToleranceReport::record`] through [`ToleranceLog::report_mut`].
#[derive(Debug, Clone, Default)]
pub(crate) struct ToleranceLog {
    leniency: Leniency,
    report: ToleranceReport,
}

impl ToleranceLog {
    /// Build a log that applies `leniency`.
    pub(crate) fn new(leniency: Leniency) -> Self {
        Self {
            leniency,
            report: ToleranceReport::default(),
        }
    }

    /// Decide whether `defect` may be repaired, recording it if so.
    ///
    /// Returns `Err(on_strict())` under [`Leniency::Strict`] for a class
    /// [`FormattingDefect::applies_by_default`] excludes, so a caller that
    /// propagates with `?` keeps byte-identical strict behaviour. Otherwise
    /// it returns `Ok(())` and the caller substitutes the value documented on
    /// the `defect` variant.
    pub(crate) fn tolerate(
        &mut self,
        defect: FormattingDefect,
        ordinal: u32,
        observed: u32,
        on_strict: impl FnOnce() -> Error,
    ) -> Result<()> {
        if !defect.applies_by_default() && !self.leniency.tolerates_formatting_defects() {
            return Err(on_strict());
        }
        self.report.record(defect, ordinal, observed);
        Ok(())
    }

    /// Decide whether the worksheet-name `defect` may be repaired, recording
    /// it if so; the counterpart of [`ToleranceLog::tolerate`] for
    /// [`Leniency::TolerateSheetNameDefects`].
    pub(crate) fn tolerate_sheet_name(
        &mut self,
        defect: SheetNameDefect,
        ordinal: u32,
        observed: u32,
        on_strict: impl FnOnce() -> Error,
    ) -> Result<()> {
        if !self.leniency.tolerates_sheet_name_defects() {
            return Err(on_strict());
        }
        self.report.record(defect, ordinal, observed);
        Ok(())
    }

    /// The report under construction, for repairs that need no policy
    /// decision because Excel applies them under every [`Leniency`] variant.
    pub(crate) fn report_mut(&mut self) -> &mut ToleranceReport {
        &mut self.report
    }

    /// Consume the log and yield the report handed to the caller.
    pub(crate) fn into_report(self) -> ToleranceReport {
        self.report
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn strict_error() -> Error {
        Error::InvalidData("strict".to_string())
    }

    #[test]
    fn strict_mode_rejects_every_opt_in_defect_and_records_nothing() {
        let mut log = ToleranceLog::new(Leniency::Strict);
        let error = log
            .tolerate(FormattingDefect::FormatStringOverrun, 3, 32, strict_error)
            .expect_err("strict mode must reject");
        assert!(error.to_string().contains("strict"));
        assert!(log.into_report().is_clean());
    }

    #[test]
    fn strict_mode_applies_the_default_formatting_repairs() {
        let mut log = ToleranceLog::new(Leniency::Strict);
        log.tolerate(FormattingDefect::FontFamily, 3, 32, strict_error)
            .expect("bFamily is repaired by default");
        assert_eq!(log.into_report().count(FormattingDefect::FontFamily), 1);
        assert!(FormattingDefect::ExtendedFormatCountMismatch.applies_by_default());
        assert!(!FormattingDefect::FormatStringOverrun.applies_by_default());
    }

    #[test]
    fn default_leniency_is_strict() {
        assert_eq!(Leniency::default(), Leniency::Strict);
        assert!(!Leniency::default().tolerates_formatting_defects());
        assert!(ToleranceLog::default().into_report().is_clean());
    }

    #[test]
    fn each_opt_in_variant_enables_exactly_its_classes() {
        let cases = [
            (Leniency::Strict, false, false),
            (Leniency::TolerateFormattingDefects, true, false),
            (Leniency::TolerateSheetNameDefects, false, true),
            (Leniency::TolerateAllDefects, true, true),
        ];
        for (leniency, formatting, sheet_names) in cases {
            assert_eq!(leniency.tolerates_formatting_defects(), formatting);
            assert_eq!(leniency.tolerates_sheet_name_defects(), sheet_names);
            let mut log = ToleranceLog::new(leniency);
            let outcome = log.tolerate_sheet_name(SheetNameDefect::Duplicate, 2, 0, strict_error);
            assert_eq!(outcome.is_ok(), sheet_names, "{leniency:?}");
            assert_eq!(log.into_report().total(), u64::from(sheet_names));
        }
        assert_eq!(
            Defect::from(SheetNameDefect::TooLong).record_type(),
            Some(0x0085)
        );
    }

    #[test]
    fn lenient_mode_records_defects_in_discovery_order() {
        let mut log = ToleranceLog::new(Leniency::TolerateFormattingDefects);
        log.tolerate(FormattingDefect::FontFamily, 3, 32, strict_error)
            .expect("lenient mode tolerates");
        log.tolerate(FormattingDefect::FormatStringOverrun, 7, 40, strict_error)
            .expect("lenient mode tolerates");
        log.tolerate(FormattingDefect::FontFamily, 5, 108, strict_error)
            .expect("lenient mode tolerates");

        let report = log.into_report();
        assert!(!report.is_clean());
        assert_eq!(report.total(), 3);
        assert_eq!(report.unrecorded(), 0);
        assert_eq!(report.count(FormattingDefect::FontFamily), 2);
        assert_eq!(report.count(FormattingDefect::FontNameEmpty), 0);

        let first = report.defects()[0];
        assert_eq!(
            first.defect(),
            Defect::Formatting(FormattingDefect::FontFamily)
        );
        assert_eq!(first.ordinal(), 3);
        assert_eq!(first.observed(), 32);
        assert_eq!(
            first.record_type(),
            Some(super::super::font::FONT_RECORD_TYPE)
        );
        assert_eq!(report.defects()[1].ordinal(), 7);
        assert_eq!(report.defects()[2].observed(), 108);
    }

    #[test]
    fn excel_compatible_repairs_are_recorded_under_every_leniency() {
        // The `CellFormatDefect` classes need no policy decision: they record
        // straight into the report, Strict included.
        for leniency in [Leniency::Strict, Leniency::TolerateFormattingDefects] {
            let mut log = ToleranceLog::new(leniency);
            log.report_mut()
                .record(CellFormatDefect::XfReference, 10, 4095);
            let report = log.into_report();
            assert_eq!(report.total(), 1, "{leniency:?} must record the repair");

            let entry = report.defects()[0];
            assert_eq!(
                entry.defect(),
                Defect::CellFormat(CellFormatDefect::XfReference)
            );
            assert_eq!(entry.ordinal(), 10);
            assert_eq!(entry.observed(), 4095);
            // The carrying record varies per occurrence (cell records, ROW,
            // COLINFO), so the class has no single record type.
            assert_eq!(entry.record_type(), None);
        }
    }

    #[test]
    fn recorded_defects_are_bounded_and_the_excess_is_counted() {
        let mut log = ToleranceLog::new(Leniency::TolerateFormattingDefects);
        let total = ToleranceReport::RECORD_LIMIT + 5;
        for ordinal in 0..total {
            log.tolerate(
                FormattingDefect::FontNameEmpty,
                ordinal as u32,
                0,
                strict_error,
            )
            .expect("lenient mode tolerates");
        }

        let report = log.into_report();
        assert_eq!(report.defects().len(), ToleranceReport::RECORD_LIMIT);
        assert_eq!(report.unrecorded(), 5);
        assert_eq!(report.total(), total as u64);
    }

    #[test]
    fn every_defect_class_maps_to_its_record_type_and_description() {
        let expectations = [
            (
                FormattingDefect::FontFamily,
                super::super::font::FONT_RECORD_TYPE,
            ),
            (
                FormattingDefect::FontNameEmpty,
                super::super::font::FONT_RECORD_TYPE,
            ),
            (
                FormattingDefect::AlignmentJustifyLastLine,
                super::super::number_format::XF_RECORD,
            ),
            (
                FormattingDefect::ExtendedFormatCountMismatch,
                super::super::number_format::XFCRC_RECORD,
            ),
            (
                FormattingDefect::FormatStringOverrun,
                super::super::number_format::FORMAT_RECORD,
            ),
        ];
        for (defect, record_type) in expectations {
            let defect = Defect::from(defect);
            assert_eq!(defect.record_type(), Some(record_type));
            assert!(!defect.description().is_empty());
        }
        let cell = Defect::from(CellFormatDefect::XfReference);
        assert_eq!(cell.record_type(), None);
        assert!(!cell.description().is_empty());
        let encoding = Defect::from(EncodingDefect::UnsupportedCodePage);
        assert_eq!(encoding.record_type(), Some(0x0042));
        assert!(!encoding.description().is_empty());
    }
}
