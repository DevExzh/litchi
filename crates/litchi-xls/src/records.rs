//! BIFF record parsing for XLS files
//!
//! This module handles the parsing of BIFF (Binary Interchange File Format)
//! records used in Excel XLS files. BIFF records contain various types of
//! data including cell values, formatting, formulas, and metadata.

use crate::error::{Error, Result};
use crate::leniency::{
    Leniency, SharedStringDefect, SheetDefect, SheetNameDefect, ToleranceLog, ToleranceReport,
    WorkbookDefect, first_unpaired_surrogate,
};
use crate::utils;
use litchi_biff::RecordRef;
use litchi_codepage::{Mbcs, Page};
use litchi_core::binary;

/// BIFF versions supported
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum BiffVersion {
    Biff2 = 0x0200,
    Biff3 = 0x0300,
    Biff4 = 0x0400,
    Biff5 = 0x0500,
    Biff8 = 0x0600,
}

impl BiffVersion {
    #[must_use]
    pub fn from_bof_version(version: u16) -> Option<Self> {
        match version {
            0x0200 | 0x0002 | 0x0007 => Some(BiffVersion::Biff2),
            0x0300 => Some(BiffVersion::Biff3),
            0x0400 => Some(BiffVersion::Biff4),
            0x0500 => Some(BiffVersion::Biff5),
            0x0600 => Some(BiffVersion::Biff8),
            _ => None,
        }
    }

    #[allow(dead_code, reason = "retained as a BIFF compatibility building block")]
    #[must_use]
    pub fn supports_unicode(&self) -> bool {
        matches!(self, BiffVersion::Biff8)
    }
}

/// BOF (Beginning of File) record
#[derive(Debug, Clone)]
pub struct BofRecord {
    pub version: BiffVersion,
    /// Raw `dt` substream type: for example 0x0005 for workbook globals or
    /// 0x0010 for a worksheet/dialog sheet. Date mode belongs to Date1904,
    /// not BOF; the following two bytes are the producer build identifier.
    pub substream_type: u16,
}

impl BofRecord {
    /// # Errors
    ///
    /// Returns an error if validation, decoding, encoding, or the requested operation fails.
    pub fn parse(data: &[u8]) -> Result<Self> {
        if data.len() < 4 {
            return Err(Error::InvalidLength {
                expected: 4,
                found: data.len(),
            });
        }

        let biff_version = binary::read_u16_le_at(data, 0)?;
        let substream_type = binary::read_u16_le_at(data, 2)?;

        let version = BiffVersion::from_bof_version(biff_version)
            .ok_or(Error::UnsupportedBiffVersion(biff_version))?;

        Ok(BofRecord {
            version,
            substream_type,
        })
    }

    /// Refuse a workbook-globals BOF written in a pre-BIFF8 layout.
    ///
    /// A BIFF8 BOF is always 16 bytes ([MS-XLS] 2.4.21); Excel 5.0/95 wrote
    /// an 8-byte BIFF5 BOF, and BIFF2-BIFF4 shorter ones still. Such a
    /// stream stores strings, formats and cells in the older layouts this
    /// BIFF8 reader does not decode, so it is refused as an unsupported
    /// version rather than misread as corrupt BIFF8. A 16-byte BOF is read as
    /// BIFF8 whatever version it declares.
    pub(crate) fn reject_pre_biff8_layout(payload: &[u8]) -> Result<()> {
        const BIFF8_BOF_LENGTH: usize = 16;
        let version = binary::read_u16_le_at(payload, 0)?;
        if version != BiffVersion::Biff8 as u16 && payload.len() < BIFF8_BOF_LENGTH {
            return Err(Error::UnsupportedBiffVersion(version));
        }
        Ok(())
    }
}

/// Dimensions record (worksheet bounds)
#[derive(Debug, Clone)]
pub struct DimensionsRecord {
    pub first_row: u32,
    pub last_row: u32,
    pub first_col: u32,
    pub last_col: u32,
}

impl DimensionsRecord {
    /// # Errors
    ///
    /// Returns an error if validation, decoding, encoding, or the requested operation fails.
    pub fn parse(data: &[u8]) -> Result<Self> {
        let dimensions = match data.len() {
            10 => {
                // BIFF5-BIFF8
                DimensionsRecord {
                    first_row: u32::from(binary::read_u16_le_at(data, 0)?),
                    last_row: u32::from(binary::read_u16_le_at(data, 2)?),
                    first_col: u32::from(binary::read_u16_le_at(data, 4)?),
                    last_col: u32::from(binary::read_u16_le_at(data, 6)?),
                }
            },
            14 => {
                // BIFF8 with 32-bit row indices
                DimensionsRecord {
                    first_row: binary::read_u32_le_at(data, 0)?,
                    last_row: binary::read_u32_le_at(data, 4)?,
                    first_col: u32::from(binary::read_u16_le_at(data, 8)?),
                    last_col: u32::from(binary::read_u16_le_at(data, 10)?),
                }
            },
            _ => {
                return Err(Error::InvalidLength {
                    expected: 10,
                    found: data.len(),
                });
            },
        };
        dimensions.validate()?;
        Ok(dimensions)
    }

    /// Validate the exclusive worksheet bounds before a projection uses them
    /// to size a row or column range.
    fn validate(&self) -> Result<()> {
        const MAX_ROWS: u32 = 65_536;
        const MAX_COLUMNS: u32 = 256;
        if self.first_row > self.last_row
            || self.last_row > MAX_ROWS
            || self.first_col > self.last_col
            || self.last_col > MAX_COLUMNS
        {
            return Err(Error::InvalidData(
                "BIFF worksheet Dimensions exceeds the XLS grid".to_owned(),
            ));
        }
        Ok(())
    }
}

/// Sheet visibility types
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum SheetVisible {
    Visible = 0x00,
    Hidden = 0x01,
    VeryHidden = 0x02,
}

impl SheetVisible {
    /// # Errors
    ///
    /// Returns an error if validation, decoding, encoding, or the requested operation fails.
    pub fn from_u8(value: u8) -> Result<Self> {
        match value & 0x3 {
            0x00 => Ok(SheetVisible::Visible),
            0x01 => Ok(SheetVisible::Hidden),
            0x02 => Ok(SheetVisible::VeryHidden),
            v => Err(Error::InvalidRecord {
                record_type: 0x0085, // BoundSheet8
                message: format!("Invalid visibility value: {v}"),
            }),
        }
    }
}

/// Sheet types
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum SheetType {
    WorkSheet,
    MacroSheet,
    ChartSheet,
    VBModule,
}

impl SheetType {
    /// # Errors
    ///
    /// Returns an error if validation, decoding, encoding, or the requested operation fails.
    pub fn from_u8(value: u8) -> Result<Self> {
        match value {
            0x00 => Ok(SheetType::WorkSheet),
            0x01 => Ok(SheetType::MacroSheet),
            0x02 => Ok(SheetType::ChartSheet),
            0x06 => Ok(SheetType::VBModule),
            v => Err(Error::InvalidRecord {
                record_type: 0x0085, // BoundSheet8
                message: format!("Invalid sheet type: {v}"),
            }),
        }
    }
}

/// `BoundSheet8` record (worksheet metadata)
#[derive(Debug, Clone)]
#[allow(dead_code, reason = "retained as a BIFF compatibility building block")]
pub struct BoundSheetRecord {
    pub position: u32,
    pub visible: SheetVisible,
    pub sheet_type: SheetType,
    pub name: String,
}

impl BoundSheetRecord {
    /// # Errors
    ///
    /// Returns an error if validation, decoding, encoding, or the requested operation fails.
    pub fn parse(data: &[u8], encoding: &Encoding) -> Result<Self> {
        Self::parse_checked(data, encoding, 0, &mut ToleranceLog::new(Leniency::Strict))
    }

    /// Parse the `sheet_index`th `BoundSheet8` record, letting `tolerance`
    /// decide whether a name that breaks the [MS-XLS] 2.4.28 rules is kept
    /// verbatim (and recorded) or refused.
    ///
    /// The Excel-compatible [`SheetDefect`] repairs are applied and recorded
    /// under every policy: reserved `stName` option bits are ignored, an
    /// `hsState` of 3 reads as very hidden, an unknown `dt` as a worksheet,
    /// and payload bytes after the name are ignored. A payload too short for
    /// its name stays a framing error.
    pub(crate) fn parse_checked(
        data: &[u8],
        encoding: &Encoding,
        sheet_index: u32,
        tolerance: &mut ToleranceLog,
    ) -> Result<Self> {
        if data.len() < 8 {
            return Err(Error::InvalidLength {
                expected: 8,
                found: data.len(),
            });
        }

        let character_count = usize::from(data[6]);
        let string_flags = data[7];
        if string_flags & 0xfe != 0 {
            // [MS-XLS] 2.5.294: "reserved (7 bits): MUST be zero, and MUST be
            // ignored" — the Format and SST parsers ignore the same bits.
            tolerance.report_mut().record(
                SheetDefect::ReservedNameFlags,
                sheet_index,
                u32::from(string_flags),
            );
        }
        let character_width = if string_flags & 1 != 0 { 2 } else { 1 };
        let name_end = 8 + character_count * character_width;
        if data.len() < name_end {
            return Err(Error::InvalidRecord {
                record_type: 0x0085,
                message: "BoundSheet8 name length does not match its payload".to_string(),
            });
        }
        if data.len() > name_end {
            tolerance.report_mut().record(
                SheetDefect::TrailingBytes,
                sheet_index,
                u32::try_from(data.len() - name_end).unwrap_or(u32::MAX),
            );
        }

        let position = binary::read_u32_le_at(data, 0)?;
        let visible = SheetVisible::from_u8(data[4]).unwrap_or_else(|_| {
            tolerance
                .report_mut()
                .record(SheetDefect::Visibility, sheet_index, u32::from(data[4]));
            SheetVisible::VeryHidden
        });
        let sheet_type = SheetType::from_u8(data[5]).unwrap_or_else(|_| {
            tolerance
                .report_mut()
                .record(SheetDefect::SheetType, sheet_index, u32::from(data[5]));
            SheetType::WorkSheet
        });

        // Skip 2 bytes and parse the name; trailing payload bytes are ignored.
        // `parse_short_string` reads only the `fHighByte` option bit.
        let name_data = &data[6..name_end];
        let name = utils::parse_short_string(name_data, encoding)?;
        if let Some(fault) = sheet_name_fault(&name) {
            let (defect, observed) = match fault {
                SheetNameFault::Empty => (SheetNameDefect::Empty, 0),
                SheetNameFault::TooLong { utf16_units } => (
                    SheetNameDefect::TooLong,
                    u32::try_from(utf16_units).unwrap_or(u32::MAX),
                ),
                SheetNameFault::ForbiddenCharacter(character) => {
                    (SheetNameDefect::ForbiddenCharacter, u32::from(character))
                },
                SheetNameFault::EdgeApostrophe => (SheetNameDefect::EdgeApostrophe, 0x27),
            };
            tolerance.tolerate_sheet_name(defect, sheet_index, observed, || {
                Error::InvalidRecord {
                    record_type: 0x0085,
                    message: format!("Invalid BoundSheet8 sheet name: {name:?}"),
                }
            })?;
        }

        Ok(BoundSheetRecord {
            position,
            visible,
            sheet_type,
            name,
        })
    }
}

/// Refuse — or, under [`Leniency::TolerateSheetNameDefects`], record — every
/// sheet name that repeats an earlier one ignoring case. Both sheets are kept
/// either way the caller continues; lookups by name find the earlier one.
pub(crate) fn check_duplicate_sheet_names<'a>(
    names: impl ExactSizeIterator<Item = &'a str>,
    tolerance: &mut ToleranceLog,
) -> Result<()> {
    let mut first_index = std::collections::HashMap::<String, u32>::new();
    first_index
        .try_reserve(names.len())
        .map_err(|_error| Error::Allocation("BoundSheet8 names"))?;
    for (index, name) in (0_u32..).zip(names) {
        match first_index.entry(crate::sheet_name::key(name)) {
            std::collections::hash_map::Entry::Vacant(slot) => {
                slot.insert(index);
            },
            std::collections::hash_map::Entry::Occupied(earlier) => {
                tolerance.tolerate_sheet_name(
                    SheetNameDefect::Duplicate,
                    index,
                    *earlier.get(),
                    || Error::InvalidRecord {
                        record_type: 0x0085,
                        message: format!("duplicate case-insensitive BoundSheet8 name: {name:?}"),
                    },
                )?;
            },
        }
    }
    Ok(())
}

/// The most UTF-16 code units a worksheet name holds, `BoundSheet8.stName`
/// ([MS-XLS] 2.4.28).
pub(crate) const SHEET_NAME_UNITS: usize = 31;

/// Why a string cannot be a BIFF8 worksheet name.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum SheetNameFault {
    /// The name is empty.
    Empty,
    /// The name has more than [`SHEET_NAME_UNITS`] UTF-16 code units.
    TooLong {
        /// The name's length in UTF-16 code units.
        utf16_units: usize,
    },
    /// The name contains a character a worksheet name MUST NOT contain.
    ForbiddenCharacter(char),
    /// The name begins or ends with an apostrophe.
    EdgeApostrophe,
}

/// Whether a worksheet name MUST NOT contain `character`: NUL, U+0003 or
/// one of `: \ * ? / [ ]` ([MS-XLS] 2.4.28).
pub(crate) const fn is_forbidden_sheet_name_character(character: char) -> bool {
    matches!(
        character,
        '\0' | '\u{0003}' | ':' | '\\' | '*' | '?' | '/' | '[' | ']'
    )
}

/// Why `name` cannot be a worksheet name under [MS-XLS] 2.4.28, or `None`
/// when it can: 1 through 31 UTF-16 code units, none of the forbidden
/// characters, and no apostrophe at either end. The reader refuses a
/// workbook with such a name, so the writer and the editors refuse to
/// author one.
pub(crate) fn sheet_name_fault(name: &str) -> Option<SheetNameFault> {
    if name.is_empty() {
        return Some(SheetNameFault::Empty);
    }
    let utf16_units = name.encode_utf16().count();
    if utf16_units > SHEET_NAME_UNITS {
        return Some(SheetNameFault::TooLong { utf16_units });
    }
    if let Some(character) = name
        .chars()
        .find(|character| is_forbidden_sheet_name_character(*character))
    {
        return Some(SheetNameFault::ForbiddenCharacter(character));
    }
    if name.starts_with('\'') || name.ends_with('\'') {
        return Some(SheetNameFault::EdgeApostrophe);
    }
    None
}

/// Codepage/encoding information
#[derive(Debug, Clone)]
pub enum Encoding {
    /// NUL-terminated byte-stream encoding with a checked code page.
    Codepage(Mbcs),
    /// UTF-16 little endian (BIFF8+)
    Utf16Le,
}

impl Encoding {
    /// Create encoding from codepage identifier
    ///
    /// # Arguments
    ///
    /// * `codepage` - Windows codepage identifier (e.g., 1252 for Western European, 1200 for UTF-16LE)
    /// # Errors
    ///
    /// Returns an error if validation, decoding, encoding, or the requested operation fails.
    pub fn from_codepage(codepage: u16) -> Result<Self> {
        match codepage {
            1200 => Ok(Encoding::Utf16Le),
            cp => Mbcs::require(u32::from(cp))
                .map(Encoding::Codepage)
                .map_err(|error| Error::Encoding(error.to_string())),
        }
    }

    /// The encoding a `CODEPAGE` record selects, falling back the way Excel,
    /// LibreOffice, and POI do when it names a page without an exact codec.
    ///
    /// Returns the encoding together with whether the fallback was taken. The
    /// fallback is Windows-1252, the page MS-XLS assumes when no `CODEPAGE`
    /// record is present; it decodes every byte, so text that the named page
    /// would have decoded differently is read lossily rather than refused.
    /// The caller records the substitution as
    /// [`crate::EncodingDefect::UnsupportedCodePage`].
    pub(crate) fn from_codepage_or_fallback(codepage: u16) -> (Self, bool) {
        match Self::from_codepage(codepage) {
            Ok(encoding) => (encoding, false),
            Err(_) => (Self::fallback(), true),
        }
    }

    /// Windows-1252, the default workbook code page.
    pub(crate) fn fallback() -> Self {
        Encoding::Codepage(Mbcs::WINDOWS_1252)
    }

    /// Decode byte data using this encoding
    ///
    /// Record terminators are handled here while the shared codec performs
    /// strict conversion without guessing format-specific boundaries.
    /// # Errors
    ///
    /// Returns an error if validation, decoding, encoding, or the requested operation fails.
    pub fn decode(&self, data: &[u8]) -> Result<String> {
        match self {
            Encoding::Utf16Le => {
                if !data.len().is_multiple_of(2) {
                    return Err(Error::Encoding(
                        "UTF-16LE text has an odd byte length".to_string(),
                    ));
                }
                let end = data
                    .as_chunks::<2>()
                    .0
                    .iter()
                    .position(|pair| *pair == [0, 0])
                    .map_or(data.len(), |units| units * 2);
                Page::UTF_16LE
                    .decode(&data[..end])
                    .map(std::borrow::Cow::into_owned)
                    .map_err(|error| Error::Encoding(error.to_string()))
            },
            Encoding::Codepage(page) => {
                let end = data
                    .iter()
                    .position(|byte| *byte == 0)
                    .unwrap_or(data.len());
                page.decode(&data[..end])
                    .map(std::borrow::Cow::into_owned)
                    .map_err(|error| Error::Encoding(error.to_string()))
            },
        }
    }
}

/// SST (Shared String Table) record
#[derive(Debug, Clone)]
pub struct SharedStringTable {
    /// Plain text for each shared string, indexed by `LabelSst.isst`.
    pub strings: Vec<String>,
    /// Optional rich-text or phonetic properties, parallel to [`Self::strings`].
    ///
    /// Boxed sparse entries keep the common plain-string case compact.
    pub properties: Vec<Option<Box<SharedStringProperties>>>,
    /// Number of shared-string references declared by the workbook.
    pub total_count: u32,
}

/// Optional BIFF8 properties attached to a shared string.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct SharedStringProperties {
    /// Font changes in strictly increasing UTF-16 character positions.
    pub formatting_runs: Vec<SharedStringFormatRun>,
    /// East Asian phonetic (ruby) text and mappings, when present.
    pub phonetic: Option<PhoneticString>,
}

impl SharedStringProperties {
    /// Split the associated string into text and logical font indices.
    /// The cell font covers any prefix before the first explicit run.
    /// A formatting change inside a surrogate pair is dropped on read,
    /// keeping the entire character in the preceding span.
    ///
    /// # Errors
    /// Returns an error when the supplied text is shorter than a run offset.
    pub fn text_runs<'a>(&self, text: &'a str, cell_font: u16) -> Result<Vec<(&'a str, u16)>> {
        split_runs(&self.formatting_runs, text, cell_font, false)
    }
}

/// [MS-XLS] 2.5.132 FormatRun offsets count UTF-16 units. Only the edit
/// path requires every boundary to be representable in the decoded text.
pub(crate) fn split_runs<'a>(
    runs: &[SharedStringFormatRun],
    text: &'a str,
    cell_font: u16,
    editing: bool,
) -> Result<Vec<(&'a str, u16)>> {
    let mut spans = Vec::new();
    let mut start = 0;
    let mut font = cell_font;
    let mut units = 0;
    let mut chars = text.chars();
    for run in runs {
        let target = usize::from(run.character_index);
        while units < target {
            let Some(ch) = chars.next() else {
                return Err(Error::InvalidData("rich text run exceeds cell text".into()));
            };
            units += ch.len_utf16();
        }
        if units != target {
            if editing {
                return Err(Error::InvalidData(
                    "a run boundary splits a UTF-16 surrogate pair".into(),
                ));
            }
            continue;
        }
        let end = text.len() - chars.as_str().len();
        if start < end {
            spans.push((&text[start..end], font));
        }
        start = end;
        font = run.font_index;
    }
    if start < text.len() {
        spans.push((&text[start..], font));
    }
    Ok(spans)
}

/// A BIFF8 `FormatRun` entry.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct SharedStringFormatRun {
    pub character_index: u16,
    pub font_index: u16,
}

/// The character repertoire used for BIFF8 phonetic text.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum PhoneticType {
    NarrowKatakana,
    WideKatakana,
    Hiragana,
    Any,
}

/// Horizontal alignment of BIFF8 phonetic text.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum PhoneticAlignment {
    General,
    Left,
    Center,
    Distributed,
}

/// East Asian phonetic text stored in an SST `ExtRst` structure.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct PhoneticString {
    pub font_index: u16,
    pub phonetic_type: PhoneticType,
    pub alignment: PhoneticAlignment,
    pub text: String,
    pub runs: Vec<PhoneticRun>,
    /// Producer-specific trailing bytes covered by `cbExtRst`.
    pub extra_data: Vec<u8>,
}

/// A BIFF8 `PhRuns` mapping from phonetic text to the base string.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct PhoneticRun {
    pub phonetic_text_index: u16,
    pub base_text_index: u16,
    pub base_text_length: u16,
}

impl SharedStringTable {
    /// Parse SST from potentially multiple records (SST + CONTINUE)
    /// # Errors
    ///
    /// Returns an error if validation, decoding, encoding, or the requested operation fails.
    ///
    /// Shared-string defects Excel reads past — an unpaired UTF-16 surrogate
    /// (decoded to U+FFFD) or an out-of-order formatting or phonetic run
    /// (dropped) — are repaired; a workbook open lists those repairs in its
    /// [`crate::ToleranceReport`] as [`crate::SharedStringDefect`]s.
    pub fn parse_from_records(records: &[RecordRef<'_>], encoding: &Encoding) -> Result<Self> {
        Self::parse_from_records_tolerant(records, encoding, &mut ToleranceReport::default())
            .map(|(table, _)| table)
    }

    /// Parse the SST and report whether it contains any formatting runs.
    pub(crate) fn parse_from_records_tolerant(
        records: &[RecordRef<'_>],
        _encoding: &Encoding,
        report: &mut ToleranceReport,
    ) -> Result<(Self, bool)> {
        if records.is_empty() {
            return Ok((
                SharedStringTable {
                    strings: Vec::new(),
                    properties: Vec::new(),
                    total_count: 0,
                },
                false,
            ));
        }

        if records[0].kind().get() != 0x00FC {
            return Err(Error::UnexpectedRecordType {
                expected: 0x00FC,
                found: records[0].kind().get(),
            });
        }
        if let Some(record) = records
            .iter()
            .skip(1)
            .find(|record| record.kind().get() != 0x003C)
        {
            return Err(Error::UnexpectedRecordType {
                expected: 0x003C,
                found: record.kind().get(),
            });
        }

        Self::parse_cursor(SstCursor::from_records(records), report)
    }

    /// # Errors
    ///
    /// Returns an error if validation, decoding, encoding, or the requested operation fails.
    pub fn parse(data: &[u8], encoding: &Encoding) -> Result<Self> {
        Self::parse_segments(&[data], encoding, &mut ToleranceReport::default())
    }

    fn parse_segments(
        segments: &[&[u8]],
        _encoding: &Encoding,
        report: &mut ToleranceReport,
    ) -> Result<Self> {
        Self::parse_cursor(SstCursor::new(segments), report).map(|(table, _)| table)
    }

    fn parse_cursor(
        mut cursor: SstCursor<'_>,
        report: &mut ToleranceReport,
    ) -> Result<(Self, bool)> {
        let mut has_rich_strings = false;
        cursor.ensure_current(8, "SST header")?;
        let total_count = cursor.read_u32_continued("SST total count")?;
        let unique_count = cursor.read_u32_continued("SST unique count")?;
        if total_count > i32::MAX as u32 || unique_count > i32::MAX as u32 {
            return Err(Error::InvalidData(
                "SST counts must be non-negative signed integers".to_string(),
            ));
        }

        let unique_count = cursor.unique_count(total_count, unique_count) as usize;
        if unique_count > cursor.remaining_total() / 3 {
            return Err(Error::InvalidData(format!(
                "SST declares {unique_count} strings but its records are too short"
            )));
        }

        let mut strings = Vec::new();
        let mut properties = Vec::new();
        strings.try_reserve_exact(unique_count).map_err(|error| {
            Error::InvalidData(format!("cannot allocate SST string index: {error}"))
        })?;
        properties
            .try_reserve_exact(unique_count)
            .map_err(|error| {
                Error::InvalidData(format!("cannot allocate SST property index: {error}"))
            })?;

        for string_index in 0..unique_count {
            cursor.string_index = string_index;
            cursor.ensure_current(3, "shared string header")?;
            let character_count = cursor.read_u16_continued("shared string character count")?;
            let flags = cursor.read_u8_continued("shared string flags")?;

            let run_count = if flags & 0x08 != 0 {
                cursor.ensure_current(2, "shared string rich-text count")?;
                cursor.read_u16_continued("shared string rich-text count")?
            } else {
                0
            };
            let extension_length = if flags & 0x04 != 0 {
                cursor.ensure_current(4, "shared string extension length")?;
                let length = cursor.read_u32_continued("shared string extension length")?;
                if length > i32::MAX as u32 {
                    return Err(Error::InvalidData(format!(
                        "shared string {string_index} has a negative extension length"
                    )));
                }
                length as usize
            } else {
                0
            };

            let text = cursor.read_characters(character_count, flags & 0x01 != 0)?;
            let formatting_runs =
                cursor.read_formatting_runs(run_count, character_count, string_index)?;
            let phonetic = if flags & 0x04 != 0 {
                let extension = cursor.read_bytes(extension_length, "shared string ExtRst")?;
                Some(parse_phonetic_string(
                    &extension,
                    character_count,
                    string_index,
                    &mut cursor.repairs,
                )?)
            } else {
                None
            };
            let property = if formatting_runs.is_empty() && phonetic.is_none() {
                None
            } else {
                has_rich_strings |= !formatting_runs.is_empty();
                Some(Box::new(SharedStringProperties {
                    formatting_runs,
                    phonetic,
                }))
            };
            strings.push(text);
            properties.push(property);
        }
        report.absorb(std::mem::take(&mut cursor.repairs));

        Ok((
            SharedStringTable {
                strings,
                properties,
                total_count,
            },
            has_rich_strings,
        ))
    }
}

/// Receives shared-string code units as [`SstCursor::walk_characters`] frames
/// them.
///
/// The implementations differ only in what they do with the code units; where
/// the units are, and which framings are refused, is decided once by the walk.
/// Runs are delivered as whole slices so that neither implementation pays the
/// per-code-unit segment lookup the framing walk would otherwise repeat.
trait CodeUnitSink {
    /// Accepts a run of little-endian UTF-16 code units. `chunk.len()` is even.
    fn push_wide(&mut self, chunk: &[u8]);

    /// Accepts a run of BIFF8 compressed-Unicode bytes. Each byte is an
    /// implicit `U+0000..=U+00FF` code unit with a zero high byte, so no
    /// compressed code unit can be a surrogate.
    fn push_compressed(&mut self, chunk: &[u8]);
}

/// Materializes the text. Compressed runs are appended as they are; the first
/// uncompressed run turns what came before it into code units, because a
/// surrogate pair may span two runs.
struct CollectedCodeUnits {
    text: String,
    units: Vec<u16>,
}

impl CollectedCodeUnits {
    fn with_capacity(count: u16) -> Result<Self> {
        let mut text = String::new();
        text.try_reserve_exact(count as usize).map_err(|error| {
            Error::InvalidData(format!("cannot allocate shared string characters: {error}"))
        })?;
        Ok(Self {
            text,
            units: Vec::new(),
        })
    }
}

impl CodeUnitSink for CollectedCodeUnits {
    fn push_wide(&mut self, chunk: &[u8]) {
        let earlier = std::mem::take(&mut self.text);
        self.units
            .reserve_exact(earlier.capacity().max(chunk.len() / 2));
        self.units.extend(earlier.encode_utf16());
        self.units.extend(
            chunk
                .as_chunks::<2>()
                .0
                .iter()
                .map(|pair| u16::from_le_bytes(*pair)),
        );
    }

    fn push_compressed(&mut self, chunk: &[u8]) {
        if !self.units.is_empty() {
            self.units.extend(chunk.iter().copied().map(u16::from));
        } else if chunk.is_ascii()
            && let Ok(text) = std::str::from_utf8(chunk)
        {
            self.text.push_str(text);
        } else {
            self.text.extend(chunk.iter().copied().map(char::from));
        }
    }
}

/// Decides UTF-16 well-formedness without materializing anything.
///
/// `String::from_utf16` succeeds exactly when every high surrogate is
/// immediately followed by a low surrogate and no low surrogate stands alone,
/// so carrying one pending high surrogate across chunks — and therefore across
/// `Continue` record boundaries, including a boundary that switches between
/// compressed and uncompressed encoding — decides the same predicate.
#[derive(Default)]
struct SurrogatePairing {
    pending_high: bool,
    malformed: bool,
}

impl SurrogatePairing {
    /// Reports whether `String::from_utf16` would have accepted the walked
    /// units. A high surrogate still pending at the end of the walk is the
    /// end-of-input case `char::decode_utf16` also refuses.
    fn is_well_formed(&self) -> bool {
        !self.malformed && !self.pending_high
    }
}

impl CodeUnitSink for SurrogatePairing {
    fn push_wide(&mut self, chunk: &[u8]) {
        let pairs = chunk.as_chunks::<2>().0;
        // A little-endian code unit is a surrogate exactly when its high byte
        // lies in `0xD8..=0xDF`, so a chunk containing no such byte cannot
        // change either flag. This test is a byte scan the compiler can widen.
        if !self.pending_high && !pairs.iter().any(|pair| pair[1] & 0xF8 == 0xD8) {
            return;
        }
        let mut pending_high = self.pending_high;
        let mut malformed = self.malformed;
        for pair in pairs {
            let unit = u16::from_le_bytes(*pair);
            if pending_high {
                pending_high = false;
                if (0xDC00..=0xDFFF).contains(&unit) {
                    continue;
                }
                // `char::decode_utf16` reports the unpaired high surrogate and
                // then re-examines this unit, so this walk re-examines it too.
                // The re-examination cannot change the answer once `malformed`
                // is set — it is kept so that the two walks have the same shape.
                malformed = true;
            }
            match unit {
                0xD800..=0xDBFF => pending_high = true,
                0xDC00..=0xDFFF => malformed = true,
                _ => {},
            }
        }
        self.pending_high = pending_high;
        self.malformed = malformed;
    }

    fn push_compressed(&mut self, chunk: &[u8]) {
        // No compressed code unit is a surrogate, so the only reachable state
        // change is that a pending high surrogate is now followed by something
        // that cannot complete it.
        if self.pending_high && !chunk.is_empty() {
            self.pending_high = false;
            self.malformed = true;
        }
    }
}

enum SstSegments<'a> {
    Slices(&'a [&'a [u8]]),
    Records(&'a [RecordRef<'a>]),
}

impl<'a> SstSegments<'a> {
    fn len(&self) -> usize {
        match self {
            Self::Slices(segments) => segments.len(),
            Self::Records(records) => records.len(),
        }
    }

    fn get(&self, index: usize) -> Option<&'a [u8]> {
        match self {
            Self::Slices(segments) => segments.get(index).copied(),
            Self::Records(records) => records.get(index).map(|record| record.payload()),
        }
    }

    fn length_before(&self, index: usize) -> usize {
        match self {
            Self::Slices(segments) => segments
                .iter()
                .take(index)
                .map(|segment| segment.len())
                .sum(),
            Self::Records(records) => records
                .iter()
                .take(index)
                .map(|record| record.payload().len())
                .sum(),
        }
    }

    fn length_after(&self, index: usize) -> usize {
        match self {
            Self::Slices(segments) => segments
                .iter()
                .skip(index)
                .map(|segment| segment.len())
                .sum(),
            Self::Records(records) => records
                .iter()
                .skip(index)
                .map(|record| record.payload().len())
                .sum(),
        }
    }
}

struct SstCursor<'a> {
    segments: SstSegments<'a>,
    segment_index: usize,
    offset: usize,
    /// Summed length of every segment before `segment_index`.
    ///
    /// [`SstCursor::logical_position`] used to recompute this sum on every
    /// call, which made indexing one shared string cost a walk over every
    /// segment behind it. It is maintained instead by
    /// [`SstCursor::advance_segment`] and restored by [`SstCursor::seek`], and
    /// a debug assertion in `logical_position` recomputes the old sum and
    /// compares, so every test run proves the two agree.
    logical_base: usize,
    /// Zero-based index of the shared string being walked: the ordinal of
    /// every repair recorded while walking it.
    string_index: usize,
    /// Repairs applied so far; the caller absorbs them into the workbook's
    /// report once the walk succeeds.
    repairs: ToleranceReport,
}

/// A cursor position that [`SstCursor::seek`] can restore exactly.
#[derive(Clone, Copy)]
struct SstPosition {
    segment_index: usize,
    offset: usize,
    logical_base: usize,
}

impl<'a> SstCursor<'a> {
    fn unique_count(&mut self, total: u32, unique: u32) -> u32 {
        if total < unique {
            self.repairs
                .record(WorkbookDefect::SharedStringReferenceCount, 0, total);
            // Excel accepts a stale unique count on a header-only SST with
            // zero uses. Never shorten a populated or partially written table.
            if total == 0 && self.remaining_total() == 0 {
                return 0;
            }
        }
        unique
    }

    fn new(segments: &'a [&'a [u8]]) -> Self {
        Self {
            segments: SstSegments::Slices(segments),
            segment_index: 0,
            offset: 0,
            logical_base: 0,
            string_index: 0,
            repairs: ToleranceReport::default(),
        }
    }

    fn from_records(records: &'a [RecordRef<'a>]) -> Self {
        Self {
            segments: SstSegments::Records(records),
            segment_index: 0,
            offset: 0,
            logical_base: 0,
            string_index: 0,
            repairs: ToleranceReport::default(),
        }
    }

    fn position(&self) -> SstPosition {
        SstPosition {
            segment_index: self.segment_index,
            offset: self.offset,
            logical_base: self.logical_base,
        }
    }

    fn seek(&mut self, at: SstPosition) {
        self.segment_index = at.segment_index;
        self.offset = at.offset;
        self.logical_base = at.logical_base;
    }

    /// Takes `N` bytes when they are all resident in the current segment.
    ///
    /// The header fields of a shared string are two or four bytes and almost
    /// always lie inside one `SST` or `Continue` payload. Reading them through
    /// [`SstCursor::read_exact`] cost a `copy_from_slice` call per field; this
    /// is one fixed-width load, and the continuation-crossing case still falls
    /// through to `read_exact`, which owns the only implementation of it.
    #[inline]
    fn take_resident<const N: usize>(&mut self) -> Option<[u8; N]> {
        let end = self.offset.checked_add(N)?;
        let bytes = <[u8; N]>::try_from(self.current().get(self.offset..end)?).ok()?;
        self.offset = end;
        Some(bytes)
    }

    fn current(&self) -> &'a [u8] {
        self.segments.get(self.segment_index).unwrap_or_default()
    }

    fn remaining(&self) -> usize {
        self.current().len().saturating_sub(self.offset)
    }

    fn ensure_current(&mut self, required: usize, context: &str) -> Result<()> {
        while self.remaining() == 0 && self.segment_index + 1 < self.segments.len() {
            self.advance_segment(context)?;
        }
        if self.remaining() < required {
            return Err(Error::UnexpectedEndOfStream(format!(
                "{context} must fit in one BIFF record"
            )));
        }
        Ok(())
    }

    fn remaining_total(&self) -> usize {
        self.remaining() + self.segments.length_after(self.segment_index + 1)
    }

    fn advance_segment(&mut self, context: &str) -> Result<()> {
        // The segment being left is `segment_index`; past the last segment
        // `current()` is empty and adds nothing, which is what the summed form
        // did when `take` ran past the end.
        self.logical_base = self.logical_base.saturating_add(self.current().len());
        self.segment_index += 1;
        self.offset = 0;
        if self.segment_index >= self.segments.len() {
            return Err(Error::UnexpectedEndOfStream(context.to_string()));
        }
        Ok(())
    }

    fn read_u8_continued(&mut self, context: &str) -> Result<u8> {
        while self.remaining() == 0 {
            self.advance_segment(context)?;
        }
        let value = self.current()[self.offset];
        self.offset += 1;
        Ok(value)
    }

    fn read_u16_continued(&mut self, context: &str) -> Result<u16> {
        if let Some(bytes) = self.take_resident::<2>() {
            return Ok(u16::from_le_bytes(bytes));
        }
        let mut bytes = [0; 2];
        self.read_exact(&mut bytes, context)?;
        Ok(u16::from_le_bytes(bytes))
    }

    fn read_u32_continued(&mut self, context: &str) -> Result<u32> {
        if let Some(bytes) = self.take_resident::<4>() {
            return Ok(u32::from_le_bytes(bytes));
        }
        let mut bytes = [0; 4];
        self.read_exact(&mut bytes, context)?;
        Ok(u32::from_le_bytes(bytes))
    }

    fn read_exact(&mut self, output: &mut [u8], context: &str) -> Result<()> {
        let mut written = 0;
        while written < output.len() {
            if self.remaining() == 0 {
                self.advance_segment(context)?;
            }
            let count = self.remaining().min(output.len() - written);
            output[written..written + count]
                .copy_from_slice(&self.current()[self.offset..self.offset + count]);
            self.offset += count;
            written += count;
        }
        Ok(())
    }

    fn read_bytes(&mut self, length: usize, context: &str) -> Result<Vec<u8>> {
        if length > self.remaining_total() {
            return Err(Error::UnexpectedEndOfStream(context.to_string()));
        }
        let mut bytes = Vec::new();
        bytes
            .try_reserve_exact(length)
            .map_err(|error| Error::InvalidData(format!("cannot allocate {context}: {error}")))?;
        bytes.resize(length, 0);
        self.read_exact(&mut bytes, context)?;
        Ok(bytes)
    }

    /// Walks `count` code units of shared-string character data, following
    /// `Continue` record boundaries and their continuation flags, and hands
    /// every code unit to `sink`.
    ///
    /// Both [`Self::read_characters`] and [`Self::measure_characters`] use
    /// this walker when character data crosses a record boundary. A compressed
    /// string that fits in the current record can be decoded directly.
    fn walk_characters<S: CodeUnitSink>(
        &mut self,
        count: u16,
        mut high_byte: bool,
        sink: &mut S,
    ) -> Result<()> {
        let count = count as usize;
        let mut consumed = 0usize;
        while consumed < count {
            let bytes_per_character = if high_byte { 2 } else { 1 };
            let remaining = self.remaining();
            let available_characters = remaining / bytes_per_character;
            let wanted = count - consumed;
            let chunk_characters = available_characters.min(wanted);

            if high_byte && !remaining.is_multiple_of(2) && chunk_characters < wanted {
                return Err(Error::InvalidData(
                    "a UTF-16 shared string is split inside a code unit".to_string(),
                ));
            }
            // `chunk_characters <= remaining / bytes_per_character`, so the
            // chunk is inside the current segment by construction.
            let chunk_bytes = chunk_characters * bytes_per_character;
            let chunk = &self.current()[self.offset..self.offset + chunk_bytes];
            if high_byte {
                sink.push_wide(chunk);
            } else {
                sink.push_compressed(chunk);
            }
            self.offset += chunk_bytes;
            consumed += chunk_characters;

            if consumed == count {
                break;
            }
            if self.remaining() != 0 {
                return Err(Error::InvalidData(
                    "shared string character data does not end at a record boundary".to_string(),
                ));
            }
            self.advance_segment("continued shared string character data")?;
            let continuation_flags = self.read_u8_continued("shared string continuation flags")?;
            if continuation_flags > 1 {
                return Err(Error::InvalidData(format!(
                    "invalid shared string continuation flags 0x{continuation_flags:02X}"
                )));
            }
            high_byte = continuation_flags == 1;
        }
        Ok(())
    }

    /// Record `defect` against the shared string being walked.
    fn record(&mut self, defect: SharedStringDefect, observed: u32) {
        let ordinal = u32::try_from(self.string_index).unwrap_or(u32::MAX);
        self.repairs.record(defect, ordinal, observed);
    }

    /// Decodes the character data, replacing each unpaired surrogate with
    /// U+FFFD as POI and LibreOffice do, and recording the repair as
    /// [`SharedStringDefect::UnpairedSurrogate`].
    fn read_characters(&mut self, count: u16, high_byte: bool) -> Result<String> {
        // A resident compressed string consists entirely of Latin-1 code units.
        // Only continued strings need to follow a possible encoding change.
        let length = usize::from(count);
        if !high_byte && length <= self.remaining() {
            let end = self.offset + length;
            let bytes = &self.current()[self.offset..end];
            self.offset = end;
            return Ok(if bytes.is_ascii() {
                std::str::from_utf8(bytes)
                    .expect("ASCII is valid UTF-8")
                    .to_owned()
            } else {
                bytes.iter().copied().map(char::from).collect()
            });
        }
        let mut sink = CollectedCodeUnits::with_capacity(count)?;
        self.walk_characters(count, high_byte, &mut sink)?;
        if sink.units.is_empty() {
            return Ok(sink.text);
        }
        match String::from_utf16(&sink.units) {
            Ok(text) => Ok(text),
            Err(_) => {
                let unit = first_unpaired_surrogate(sink.units.iter().copied()).unwrap_or_default();
                self.record(SharedStringDefect::UnpairedSurrogate, u32::from(unit));
                Ok(String::from_utf16_lossy(&sink.units))
            },
        }
    }

    /// Advances over exactly the character data [`Self::read_characters`] would
    /// consume, and refuses exactly the inputs it refuses, without allocating
    /// the `Vec<u16>`, allocating the `String`, or transcoding to UTF-8.
    ///
    /// UTF-16 well-formedness is still decided, streaming, as the walk runs. A
    /// malformed string takes a cold path that rewinds and materializes the
    /// same span, so that its repair is recorded by the identical code as the
    /// materializing path's.
    fn measure_characters(&mut self, count: u16, high_byte: bool) -> Result<()> {
        let restart = self.position();
        let mut sink = SurrogatePairing::default();
        self.walk_characters(count, high_byte, &mut sink)?;
        if sink.is_well_formed() {
            return Ok(());
        }
        // Cold path only: the walk above has already proven this string is
        // malformed, so the cost of walking it a second time does not matter.
        self.seek(restart);
        self.read_characters(count, high_byte).map(|_| ())
    }

    /// Retains every formatting run, for the eager `SharedStringTable`.
    fn read_formatting_runs(
        &mut self,
        count: u16,
        character_count: u16,
        string_index: usize,
    ) -> Result<Vec<SharedStringFormatRun>> {
        self.walk_formatting_runs(count, character_count, string_index)
    }

    /// Walks `count` formatting runs, validating each one, and hands the ones
    /// inside the text to `S`.
    ///
    /// The eager table and the positional index retain valid formatting
    /// runs. Decoding the text alone uses [`MeasuredRuns`] without allocating
    /// a second copy.
    ///
    /// The reservation is part of the sink, so the measure sink also drops the
    /// refusal that guarded it: see [`MeasuredRuns`].
    fn walk_formatting_runs<S: FormatRunSink>(
        &mut self,
        count: u16,
        character_count: u16,
        string_index: usize,
    ) -> Result<S> {
        let mut runs = S::with_capacity(count)?;
        let mut previous = None;
        for _ in 0..count {
            let character_index = self.read_u16_continued("shared string formatting run")?;
            let font_index = self.read_u16_continued("shared string formatting run")?;
            if character_index > character_count
                || previous.is_some_and(|value| character_index <= value)
            {
                // A run past the text or out of order is dropped; the text and
                // every other run survive.
                debug_assert_eq!(string_index, self.string_index);
                self.record(
                    SharedStringDefect::FormattingRun,
                    u32::from(character_index),
                );
                continue;
            }
            previous = Some(character_index);
            if character_index < character_count {
                runs.push(SharedStringFormatRun {
                    character_index,
                    font_index,
                });
            }
        }
        Ok(runs)
    }
}

fn parse_phonetic_string(
    data: &[u8],
    base_character_count: u16,
    string_index: usize,
    repairs: &mut ToleranceReport,
) -> Result<PhoneticString> {
    let ordinal = u32::try_from(string_index).unwrap_or(u32::MAX);
    if data.len() < 14 {
        return Err(Error::InvalidLength {
            expected: 14,
            found: data.len(),
        });
    }
    // Both the marker and inner byte count are producer-controlled reserved
    // compatibility fields. MS-XLS requires readers to ignore the marker, and
    // Excel/POI accept stale inner counts while honoring outer cbExtRst.
    let _reserved = binary::read_u16_le(data, 0)?;
    let _payload_length = binary::read_u16_le(data, 2)?;

    let font_index = binary::read_u16_le(data, 4)?;
    let options = binary::read_u16_le(data, 6)?;
    let phonetic_type = match options & 0x0003 {
        0 => PhoneticType::NarrowKatakana,
        1 => PhoneticType::WideKatakana,
        2 => PhoneticType::Hiragana,
        _ => PhoneticType::Any,
    };
    let alignment = match (options >> 2) & 0x0003 {
        0 => PhoneticAlignment::General,
        1 => PhoneticAlignment::Left,
        2 => PhoneticAlignment::Center,
        _ => PhoneticAlignment::Distributed,
    };

    let run_count = binary::read_u16_le(data, 8)?;
    let character_count = binary::read_u16_le(data, 10)?;
    let repeated_character_count = binary::read_u16_le(data, 12)?;
    if run_count > 32767 || character_count > 32767 || character_count != repeated_character_count {
        return Err(Error::InvalidData(format!(
            "shared string {string_index} has invalid ExtRst string counts"
        )));
    }
    let text_byte_length = usize::from(character_count)
        .checked_mul(2)
        .ok_or_else(|| Error::InvalidData("ExtRst text length overflow".to_string()))?;
    let run_byte_length = usize::from(run_count)
        .checked_mul(6)
        .ok_or_else(|| Error::InvalidData("ExtRst run length overflow".to_string()))?;
    let required = 14usize
        .checked_add(text_byte_length)
        .and_then(|length| length.checked_add(run_byte_length))
        .ok_or_else(|| Error::InvalidData("ExtRst length overflow".to_string()))?;
    if required > data.len() {
        return Err(Error::InvalidLength {
            expected: required,
            found: data.len(),
        });
    }

    let text_bytes = &data[14..14 + text_byte_length];
    let text_words: Vec<u16> = text_bytes
        .as_chunks::<2>()
        .0
        .iter()
        .map(|bytes| u16::from_le_bytes([bytes[0], bytes[1]]))
        .collect();
    let text = String::from_utf16(&text_words).unwrap_or_else(|_| {
        let unit = first_unpaired_surrogate(text_words.iter().copied()).unwrap_or_default();
        repairs.record(
            SharedStringDefect::PhoneticSurrogate,
            ordinal,
            u32::from(unit),
        );
        String::from_utf16_lossy(&text_words)
    });

    let mut runs = Vec::with_capacity(run_count as usize);
    let mut offset = 14 + text_byte_length;
    let mut previous_phonetic = None;
    let mut previous_base = None;
    let mut total_base_length = 0usize;
    for run_index in 0..run_count {
        let phonetic_text_index = binary::read_u16_le(data, offset)?;
        let base_text_index = binary::read_u16_le(data, offset + 2)?;
        let base_text_length = binary::read_u16_le(data, offset + 4)?;
        if phonetic_text_index > 32767
            || base_text_index > 32767
            || base_text_length > 32767
            || phonetic_text_index >= character_count
            || base_text_index >= base_character_count
            || previous_phonetic.is_some_and(|value| phonetic_text_index <= value)
            || previous_base.is_some_and(|value| base_text_index <= value)
        {
            // The run is dropped; the phonetic text and the other runs stay.
            repairs.record(
                SharedStringDefect::PhoneticRun,
                ordinal,
                u32::from(run_index),
            );
            offset += 6;
            continue;
        }
        total_base_length = total_base_length.saturating_add(base_text_length as usize);
        previous_phonetic = Some(phonetic_text_index);
        previous_base = Some(base_text_index);
        runs.push(PhoneticRun {
            phonetic_text_index,
            base_text_index,
            base_text_length,
        });
        offset += 6;
    }
    if total_base_length > base_character_count as usize {
        repairs.record(
            SharedStringDefect::PhoneticRun,
            ordinal,
            u32::from(run_count),
        );
        runs.clear();
    }

    Ok(PhoneticString {
        font_index,
        phonetic_type,
        alignment,
        text,
        runs,
        extra_data: data[required..].to_vec(),
    })
}

#[derive(Debug, Clone, Copy)]
pub(crate) struct SharedStringSstSegment {
    pub(crate) source_offset: u64,
    pub(crate) logical_offset: usize,
    pub(crate) len: usize,
}

#[derive(Debug, Clone, Copy)]
pub(crate) struct SharedStringEntryLocation {
    pub(crate) start: usize,
    pub(crate) end: usize,
}

#[derive(Debug)]
pub(crate) struct SharedStringSstScan {
    pub(crate) segments: Vec<SharedStringSstSegment>,
    pub(crate) entries: Vec<SharedStringEntryLocation>,
    // Sorted by SST slot. An empty table is the workbook-wide fast path.
    pub(crate) rich: RichStrings,
}

type RichStrings = Vec<(u32, Vec<SharedStringFormatRun>)>;

impl SharedStringSstScan {
    pub(crate) fn empty() -> Self {
        Self {
            segments: Vec::new(),
            entries: Vec::new(),
            rich: Vec::new(),
        }
    }
}

#[derive(Debug)]
pub(crate) enum SharedStringScanError {
    Biff(Error),
    Invalid(String),
    Allocation {
        resource: &'static str,
        requested: usize,
    },
}

impl From<Error> for SharedStringScanError {
    fn from(error: Error) -> Self {
        Self::Biff(error)
    }
}

impl<'a> SstCursor<'a> {
    /// The cursor's offset in the concatenation of every segment, which is what
    /// a [`SharedStringEntryLocation`] records.
    ///
    /// The summed form this replaces walked every segment behind the cursor on
    /// every call, and the SST scan calls it twice per shared string, so
    /// indexing an SST spread over `s` `Continue` records cost O(strings × s).
    /// The debug assertion recomputes that sum, so every debug test run — the
    /// corpus differential included — proves the maintained base still equals
    /// it. It also means the O(1) form is an optimization of release builds
    /// only; a debug build still pays the walk, on purpose.
    fn logical_position(&self) -> usize {
        debug_assert_eq!(
            self.logical_base,
            self.segments.length_before(self.segment_index),
            "SST cursor logical base drifted from the segments behind it"
        );
        self.logical_base.saturating_add(self.offset)
    }
}

/// What a shared-string walk does with the character data.
///
/// Every other part of one shared string — the header, the flags, the rich-text
/// run count, the `ExtRst` phonetic block and the `Continue` framing between
/// them — is walked once, by [`walk_one_shared_string`], for both modes.
trait SharedStringText: Sized {
    fn consume(cursor: &mut SstCursor<'_>, count: u16, high_byte: bool) -> Result<Self>;
}

impl SharedStringText for String {
    fn consume(cursor: &mut SstCursor<'_>, count: u16, high_byte: bool) -> Result<Self> {
        cursor.read_characters(count, high_byte)
    }
}

/// The measure-only mode: the character data is validated and stepped over, and
/// nothing is retained.
struct MeasuredText;

impl SharedStringText for MeasuredText {
    fn consume(cursor: &mut SstCursor<'_>, count: u16, high_byte: bool) -> Result<Self> {
        cursor.measure_characters(count, high_byte).map(|()| Self)
    }
}

/// What a formatting-run walk does with the runs it validates.
///
/// Every run is read and checked the same way whichever sink is used; the sink
/// decides only whether the runs inside the text are retained.
trait FormatRunSink: Sized {
    /// Reserves room for at most `count` runs, or refuses.
    fn with_capacity(count: u16) -> Result<Self>;

    /// Accepts one validated run that falls inside the string's text.
    fn push(&mut self, run: SharedStringFormatRun);
}

impl FormatRunSink for Vec<SharedStringFormatRun> {
    fn with_capacity(count: u16) -> Result<Self> {
        let mut runs = Self::new();
        runs.try_reserve_exact(count as usize).map_err(|error| {
            Error::InvalidData(format!(
                "cannot allocate shared string formatting runs: {error}"
            ))
        })?;
        Ok(runs)
    }

    fn push(&mut self, run: SharedStringFormatRun) {
        // The inherent `Vec::push`, spelled so that it cannot be read as the
        // trait method being defined here.
        Vec::push(self, run);
    }
}

/// The measure-only mode: the runs are validated in the same order and nothing
/// is retained, so no allocation is attempted per shared string.
///
/// Dropping the allocation drops the refusal that guarded it. Under an
/// allocator that cannot hand out `count * 4` bytes (at most 256 KiB), the
/// `Vec` sink refuses with `cannot allocate shared string formatting runs`
/// *before* reading a run; this sink walks the runs instead, so such a string
/// either succeeds or is refused by whichever run check it actually fails. That
/// is the one place where the two sinks are not interchangeable, and it needs
/// an exhausted allocator to reach: nothing about the input decides it.
struct MeasuredRuns;

impl FormatRunSink for MeasuredRuns {
    fn with_capacity(_count: u16) -> Result<Self> {
        Ok(Self)
    }

    fn push(&mut self, _run: SharedStringFormatRun) {}
}

/// Parses one shared string, returning its text.
fn parse_one_shared_string(
    cursor: &mut SstCursor<'_>,
    string_index: usize,
) -> Result<String, SharedStringScanError> {
    walk_one_shared_string::<String>(cursor, string_index, None)
}

fn walk_one_shared_string<T: SharedStringText>(
    cursor: &mut SstCursor<'_>,
    string_index: usize,
    rich: Option<&mut RichStrings>,
) -> Result<T, SharedStringScanError> {
    cursor.string_index = string_index;
    cursor
        .ensure_current(3, "shared string header")
        .map_err(SharedStringScanError::Biff)?;
    let character_count = cursor
        .read_u16_continued("shared string character count")
        .map_err(SharedStringScanError::Biff)?;
    let flags = cursor
        .read_u8_continued("shared string flags")
        .map_err(SharedStringScanError::Biff)?;
    let run_count = if flags & 0x08 != 0 {
        cursor
            .ensure_current(2, "shared string rich-text count")
            .map_err(SharedStringScanError::Biff)?;
        cursor
            .read_u16_continued("shared string rich-text count")
            .map_err(SharedStringScanError::Biff)?
    } else {
        0
    };
    let extension_length = if flags & 0x04 != 0 {
        cursor
            .ensure_current(4, "shared string extension length")
            .map_err(SharedStringScanError::Biff)?;
        let length = cursor
            .read_u32_continued("shared string extension length")
            .map_err(SharedStringScanError::Biff)?;
        if length > i32::MAX as u32 {
            return Err(SharedStringScanError::Invalid(format!(
                "shared string {string_index} has a negative extension length"
            )));
        }
        length as usize
    } else {
        0
    };

    let value = T::consume(cursor, character_count, flags & 0x01 != 0)
        .map_err(SharedStringScanError::Biff)?;
    // Index the runs once, alongside the locator. Decoding an individual
    // value later never allocates for formatting, even for a rich entry.
    if run_count != 0
        && let Some(rich) = rich
    {
        let runs = cursor.read_formatting_runs(run_count, character_count, string_index)?;
        if !runs.is_empty() {
            rich.try_reserve(1)
                .map_err(|_| SharedStringScanError::Allocation {
                    resource: "rich SST index",
                    requested: rich.len() + 1,
                })?;
            rich.push((string_index as u32, runs));
        }
    } else {
        cursor.walk_formatting_runs::<MeasuredRuns>(run_count, character_count, string_index)?;
    }
    if flags & 0x04 != 0 {
        let extension = cursor
            .read_bytes(extension_length, "shared string ExtRst")
            .map_err(SharedStringScanError::Biff)?;
        parse_phonetic_string(
            &extension,
            character_count,
            string_index,
            &mut cursor.repairs,
        )
        .map_err(SharedStringScanError::Biff)?;
    }
    Ok(value)
}

/// Scan the SST for each string's location, recording in `report` every
/// repair a decode of the string will apply (see [`SharedStringDefect`]).
pub(crate) fn scan_shared_string_records(
    records: &[RecordRef<'_>],
    report: &mut ToleranceReport,
) -> Result<SharedStringSstScan, SharedStringScanError> {
    scan_shared_string_records_as::<MeasuredText>(records, report)
}

/// The SST offset scan, parameterised by what it does with each string's
/// character data.
///
/// Production only ever instantiates it with [`MeasuredText`]. The tests also
/// instantiate it with `String`, which is what the scan did before the measure
/// path existed, so the differential harness compares two instantiations of one
/// framing walk rather than two hand-written walks that could drift apart.
fn scan_shared_string_records_as<T: SharedStringText>(
    records: &[RecordRef<'_>],
    report: &mut ToleranceReport,
) -> Result<SharedStringSstScan, SharedStringScanError> {
    if records.is_empty() {
        return Ok(SharedStringSstScan::empty());
    }
    if records[0].kind().get() != 0x00FC {
        return Err(SharedStringScanError::Biff(Error::UnexpectedRecordType {
            expected: 0x00FC,
            found: records[0].kind().get(),
        }));
    }
    if let Some(record) = records
        .iter()
        .skip(1)
        .find(|record| record.kind().get() != 0x003C)
    {
        return Err(SharedStringScanError::Biff(Error::UnexpectedRecordType {
            expected: 0x003C,
            found: record.kind().get(),
        }));
    }

    let mut segments = Vec::new();
    segments
        .try_reserve_exact(records.len())
        .map_err(|_| SharedStringScanError::Allocation {
            resource: "SST segment locator",
            requested: records.len(),
        })?;
    let mut logical_offset = 0usize;
    for record in records {
        let payload = record.payload();
        let next = logical_offset.checked_add(payload.len()).ok_or_else(|| {
            SharedStringScanError::Invalid("SST payload length overflow".to_owned())
        })?;
        segments.push(SharedStringSstSegment {
            source_offset: (record.offset() as u64).saturating_add(4),
            logical_offset,
            len: payload.len(),
        });
        logical_offset = next;
    }

    let mut cursor = SstCursor::from_records(records);
    cursor
        .ensure_current(8, "SST header")
        .map_err(SharedStringScanError::Biff)?;
    let total_count = cursor
        .read_u32_continued("SST total count")
        .map_err(SharedStringScanError::Biff)?;
    let unique_count = cursor
        .read_u32_continued("SST unique count")
        .map_err(SharedStringScanError::Biff)?;
    if total_count > i32::MAX as u32 || unique_count > i32::MAX as u32 {
        return Err(SharedStringScanError::Invalid(
            "SST counts must be non-negative signed integers".to_owned(),
        ));
    }
    let unique_count = cursor.unique_count(total_count, unique_count);
    let unique_count = usize::try_from(unique_count).map_err(|_| {
        SharedStringScanError::Invalid("SST unique count does not fit in usize".to_owned())
    })?;
    if unique_count > logical_offset.saturating_sub(8) / 3 {
        return Err(SharedStringScanError::Invalid(format!(
            "SST declares {unique_count} strings but its records are too short"
        )));
    }
    let mut entries = Vec::new();
    entries
        .try_reserve_exact(unique_count)
        .map_err(|_| SharedStringScanError::Allocation {
            resource: "SST entry locator",
            requested: unique_count,
        })?;
    let mut rich = Vec::new();
    for string_index in 0..unique_count {
        let start = cursor.logical_position();
        // The scan retains offsets, never text, so production walks the string
        // rather than decoding it. The walk refuses the same inputs at the same
        // point in the sequence, with the same typed errors.
        walk_one_shared_string::<T>(&mut cursor, string_index, Some(&mut rich))?;
        let end = cursor.logical_position();
        entries.push(SharedStringEntryLocation { start, end });
    }
    report.absorb(std::mem::take(&mut cursor.repairs));

    Ok(SharedStringSstScan {
        segments,
        entries,
        rich,
    })
}

/// Decode one shared string located by a prior scan. The scan already
/// recorded every repair the decode applies, so the decode's own record of
/// them is discarded.
pub(crate) fn decode_shared_string_entry(
    segments: &[&[u8]],
) -> Result<String, SharedStringScanError> {
    let mut cursor = SstCursor::new(segments);
    parse_one_shared_string(&mut cursor, 0)
}

#[cfg(test)]
mod sst_measure_tests {
    use super::*;
    use litchi_biff::{Encoder, Kind, Record as Frame, RecordRef, Records};
    use litchi_cfb::SharedOleFile;
    use litchi_core::OwnedSource;
    use std::path::{Path, PathBuf};
    use std::sync::Arc;

    /// The outcome [`scan_both_ways`] reports for a scan that succeeded by
    /// decoding an unpaired surrogate lossily and recording the repair. Both
    /// walks record it through the identical `read_characters` code, the
    /// measure-only walk on its cold path.
    const LOSSY_SURROGATE: &str = "lossy: unpaired surrogate repaired";

    fn frame(kind: u16, payload: &[u8]) -> Frame {
        let mut encoder = Encoder::new(litchi_biff::Limits::default()).expect("valid BIFF limits");
        encoder
            .push(Kind::from_wire(kind), payload)
            .expect("test frame fits the BIFF wire limit");
        Frame::open(encoder.finish(), litchi_biff::Limits::default())
            .expect("test frame is complete")
    }

    /// Frames `payloads` as one `SST` record followed by `Continue` records.
    fn sst_frames(payloads: &[Vec<u8>]) -> Vec<Frame> {
        payloads
            .iter()
            .enumerate()
            .map(|(index, payload)| frame(if index == 0 { 0x00FC } else { 0x003C }, payload))
            .collect()
    }

    fn sst_header(total: u32, unique: u32) -> Vec<u8> {
        let mut header = Vec::new();
        header.extend_from_slice(&total.to_le_bytes());
        header.extend_from_slice(&unique.to_le_bytes());
        header
    }

    /// Renders a scan outcome as text so that two instantiations can be compared
    /// exactly, including every error message.
    fn describe(result: &Result<SharedStringSstScan, SharedStringScanError>) -> String {
        match result {
            Ok(scan) => {
                let entries: Vec<(usize, usize)> = scan
                    .entries
                    .iter()
                    .map(|entry| (entry.start, entry.end))
                    .collect();
                format!("ok {entries:?}")
            },
            Err(SharedStringScanError::Biff(error)) => format!("biff {error}"),
            Err(SharedStringScanError::Invalid(message)) => format!("invalid {message}"),
            Err(SharedStringScanError::Allocation {
                resource,
                requested,
            }) => format!("allocation {resource} {requested}"),
        }
    }

    /// One instantiation of the scan, described together with its repairs.
    fn scan_with<T: SharedStringText>(records: &[RecordRef<'_>]) -> String {
        let mut report = ToleranceReport::default();
        let result = scan_shared_string_records_as::<T>(records, &mut report);
        let repairs = report
            .defects()
            .iter()
            .map(|entry| {
                format!(
                    "{:?}@{}={:#x}",
                    entry.defect(),
                    entry.ordinal(),
                    entry.observed()
                )
            })
            .collect::<Vec<_>>();
        if repairs.is_empty() {
            describe(&result)
        } else {
            format!("{} repaired {repairs:?}", describe(&result))
        }
    }

    /// Runs both instantiations of the scan over the same records and asserts
    /// they agree exactly — outcome and repairs. Returns that shared outcome,
    /// condensed to [`LOSSY_SURROGATE`] when it succeeded by repairing an
    /// unpaired surrogate.
    fn scan_both_ways(records: &[RecordRef<'_>]) -> String {
        let measured = scan_with::<MeasuredText>(records);
        let materialized = scan_with::<String>(records);
        assert_eq!(
            measured, materialized,
            "the measure-only walk and the materializing walk disagree"
        );
        if measured.starts_with("ok ") && measured.contains("UnpairedSurrogate") {
            LOSSY_SURROGATE.to_string()
        } else {
            measured
        }
    }

    fn scan_payloads(payloads: &[Vec<u8>]) -> String {
        let frames = sst_frames(payloads);
        let records: Vec<RecordRef<'_>> = frames.iter().map(Frame::as_ref).collect();
        scan_both_ways(&records)
    }

    #[test]
    fn a_complete_sst_with_too_few_declared_references_reports_its_original_count() {
        let mut payload = sst_header(1, 2);
        payload.extend_from_slice(b"\x01\x00\x00a\x01\x00\x00b");
        let mut eager = ToleranceReport::default();
        let table =
            SharedStringTable::parse_segments(&[&payload], &Encoding::Utf16Le, &mut eager).unwrap();
        assert_eq!(table.total_count, 1);
        assert_eq!(table.strings, ["a", "b"]);

        let frames = sst_frames(&[payload]);
        let records: Vec<_> = frames.iter().map(Frame::as_ref).collect();
        let mut indexed = ToleranceReport::default();
        assert_eq!(
            scan_shared_string_records(&records, &mut indexed)
                .unwrap()
                .entries
                .len(),
            2
        );
        for report in [&eager, &indexed] {
            assert_eq!(report.total(), 1);
            assert_eq!(report.count(WorkbookDefect::SharedStringReferenceCount), 1);
            let defect = report.defects()[0];
            assert_eq!(
                (defect.record_type(), defect.ordinal(), defect.observed()),
                (Some(0x00fc), 0, 1)
            );
        }
    }

    /// One uncompressed string of `units`, entirely inside the `SST` record.
    fn one_wide_string(units: &[u16]) -> Vec<Vec<u8>> {
        let mut payload = sst_header(1, 1);
        payload.extend_from_slice(&(units.len() as u16).to_le_bytes());
        payload.push(0x01);
        for unit in units {
            payload.extend_from_slice(&unit.to_le_bytes());
        }
        vec![payload]
    }

    /// The same string split after `split_after` code units, so the remainder
    /// arrives in a `Continue` record that re-declares the encoding.
    fn one_wide_string_split(units: &[u16], split_after: usize) -> Vec<Vec<u8>> {
        let mut first = sst_header(1, 1);
        first.extend_from_slice(&(units.len() as u16).to_le_bytes());
        first.push(0x01);
        for unit in &units[..split_after] {
            first.extend_from_slice(&unit.to_le_bytes());
        }
        let mut second = vec![0x01u8];
        for unit in &units[split_after..] {
            second.extend_from_slice(&unit.to_le_bytes());
        }
        vec![first, second]
    }

    /// One string whose code units are delivered in the given runs. The first
    /// run lives in the `SST` record and every later run opens a `Continue`
    /// record with its own encoding flag, so a string can switch between
    /// compressed and uncompressed more than once.
    fn one_string_in_runs(runs: &[(bool, Vec<u16>)]) -> Vec<Vec<u8>> {
        let total: usize = runs.iter().map(|(_, units)| units.len()).sum();
        let mut payloads = Vec::new();
        for (index, (wide, units)) in runs.iter().enumerate() {
            let mut payload = if index == 0 {
                let mut head = sst_header(1, 1);
                head.extend_from_slice(&(total as u16).to_le_bytes());
                head
            } else {
                Vec::new()
            };
            payload.push(u8::from(*wide));
            for unit in units {
                if *wide {
                    payload.extend_from_slice(&unit.to_le_bytes());
                } else {
                    payload.push(u8::try_from(*unit).expect("a compressed unit fits in one byte"));
                }
            }
            payloads.push(payload);
        }
        payloads
    }

    /// An uncompressed head continued by a compressed tail, which is the
    /// boundary that can strand a high surrogate against bytes that cannot
    /// complete it.
    fn wide_head_compressed_tail(head: &[u16], tail: &[u8]) -> Vec<Vec<u8>> {
        let mut first = sst_header(1, 1);
        first.extend_from_slice(&((head.len() + tail.len()) as u16).to_le_bytes());
        first.push(0x01);
        for unit in head {
            first.extend_from_slice(&unit.to_le_bytes());
        }
        let mut second = vec![0x00u8];
        second.extend_from_slice(tail);
        vec![first, second]
    }

    #[test]
    fn a_lone_high_surrogate_is_decoded_lossily_and_recorded() {
        let frames = sst_frames(&one_wide_string(&[0xD800]));
        let records: Vec<RecordRef<'_>> = frames.iter().map(Frame::as_ref).collect();

        let mut report = ToleranceReport::default();
        let scan = scan_shared_string_records(&records, &mut report)
            .unwrap_or_else(|_| panic!("a lone high surrogate is decoded lossily"));
        assert_eq!(scan.entries.len(), 1);
        assert_eq!(report.total(), 1);
        let entry = report.defects()[0];
        assert_eq!(
            entry.defect(),
            crate::leniency::Defect::SharedString(SharedStringDefect::UnpairedSurrogate)
        );
        assert_eq!(entry.ordinal(), 0, "the shared-string index");
        assert_eq!(entry.observed(), 0xD800, "the unpaired code unit");
        assert_eq!(scan_both_ways(&records), LOSSY_SURROGATE);

        // The lazy decode the source-backed reader runs later yields U+FFFD.
        let payload = records[0].payload();
        let text = decode_shared_string_entry(&[&payload[8..]])
            .unwrap_or_else(|_| panic!("the lazy decode is lossy too"));
        assert_eq!(text, "\u{FFFD}");
    }

    #[test]
    fn every_unpaired_surrogate_shape_is_decoded_lossily() {
        let shapes: [(&str, Vec<u16>); 6] = [
            ("trailing high surrogate", vec![0x0041, 0xD800]),
            ("leading low surrogate", vec![0xDC00, 0x0041]),
            ("high surrogate before a plain unit", vec![0xD800, 0x0041]),
            ("two high surrogates", vec![0xD800, 0xD800]),
            ("low surrogate after a pair", vec![0xD800, 0xDC00, 0xDC00]),
            ("high surrogate at the maximum", vec![0xDBFF, 0x0041]),
        ];
        for (name, units) in shapes {
            let frames = sst_frames(&one_wide_string(&units));
            let records: Vec<RecordRef<'_>> = frames.iter().map(Frame::as_ref).collect();
            assert_eq!(scan_both_ways(&records), LOSSY_SURROGATE, "{name}");
        }
    }

    #[test]
    fn a_surrogate_pair_split_across_a_continue_record_is_accepted() {
        // The high surrogate ends the SST record and the low surrogate opens the
        // Continue record, so the pairing state has to survive the boundary.
        let payloads = one_wide_string_split(&[0xD800, 0xDC00], 1);
        assert_eq!(scan_payloads(&payloads), "ok [(8, 16)]");
    }

    #[test]
    fn a_high_surrogate_stranded_by_a_compressed_continuation_is_repaired() {
        // No compressed code unit can be a low surrogate, so the pending high
        // surrogate from the previous record can never be completed.
        let payloads = wide_head_compressed_tail(&[0x0041, 0xD800], b"BC");
        assert_eq!(scan_payloads(&payloads), LOSSY_SURROGATE);
    }

    #[test]
    fn a_high_surrogate_ending_a_string_before_a_compressed_continuation_is_repaired() {
        // The pending high surrogate is the last unit of the wide run and the
        // continuation carries no unit at all, which is the end-of-input case.
        let payloads = wide_head_compressed_tail(&[0xD800], b"");
        assert_eq!(scan_payloads(&payloads), LOSSY_SURROGATE);
    }

    #[test]
    fn a_pending_high_surrogate_cannot_be_completed_across_an_intervening_run() {
        // `String::from_utf16` refuses `[D800, 0041, DC00]`: the high surrogate
        // is stranded by the plain unit and the low surrogate is then stray.
        // Both shapes need three runs, because only then does a run that cannot
        // complete the pair sit between the two halves.
        for middle in [(false, vec![0x0041u16]), (true, vec![0x0041u16])] {
            let runs = [
                (true, vec![0xD800u16]),
                middle.clone(),
                (true, vec![0xDC00u16]),
            ];
            assert_eq!(
                scan_payloads(&one_string_in_runs(&runs)),
                LOSSY_SURROGATE,
                "a pair must not form across {middle:?}"
            );
        }
    }

    #[test]
    fn a_pair_still_forms_across_an_empty_intervening_run() {
        // An empty run carries no code unit, so it cannot strand anything and
        // the pair is still complete. This is the boundary case that stops the
        // rule above from being stated as "any intervening run".
        let runs = [
            (true, vec![0xD800u16]),
            (false, Vec::new()),
            (true, vec![0xDC00u16]),
        ];
        assert_eq!(scan_payloads(&one_string_in_runs(&runs)), "ok [(8, 17)]");
    }

    #[test]
    fn measuring_and_materializing_agree_over_every_three_run_delivery() {
        const UNITS: [u16; 8] = [
            0x0041, 0x00FF, 0xD7FF, 0xD800, 0xDBFF, 0xDC00, 0xDFFF, 0xE000,
        ];
        let mut compared = 0usize;
        for first in UNITS {
            for middle in UNITS {
                for last in UNITS {
                    let mut deliveries = vec![vec![
                        (true, vec![first]),
                        (true, vec![middle]),
                        (true, vec![last]),
                    ]];
                    if middle <= 0x00FF {
                        deliveries.push(vec![
                            (true, vec![first]),
                            (false, vec![middle]),
                            (true, vec![last]),
                        ]);
                    }
                    for runs in deliveries {
                        scan_payloads(&one_string_in_runs(&runs));
                        compared += 1;
                    }
                }
            }
        }
        assert_eq!(compared, 640);
    }

    #[test]
    fn a_pair_survives_a_long_plain_run_before_it() {
        // Long enough that the chunk-level surrogate pre-scan takes its fast
        // exit on the leading units and still reports the trailing defect.
        let mut units = vec![0x0041u16; 512];
        units.push(0xD800);
        let payloads = one_wide_string(&units);
        assert_eq!(scan_payloads(&payloads), LOSSY_SURROGATE);

        units.push(0xDC00);
        let payloads = one_wide_string(&units);
        assert_eq!(scan_payloads(&payloads), "ok [(8, 1039)]");
    }

    #[test]
    fn measuring_and_materializing_agree_over_every_short_code_unit_sequence() {
        // Both surrogate halves, both extremes of each half, a plain unit, a
        // unit whose high byte neighbours the surrogate block, and the
        // replacement character.
        const UNITS: [u16; 8] = [
            0x0041, 0x00FF, 0xD7FF, 0xD800, 0xDBFF, 0xDC00, 0xDFFF, 0xE000,
        ];
        let mut sequences: Vec<Vec<u16>> = UNITS.iter().map(|unit| vec![*unit]).collect();
        for first in UNITS {
            for second in UNITS {
                sequences.push(vec![first, second]);
                for third in UNITS {
                    sequences.push(vec![first, second, third]);
                }
            }
        }
        let mut compared = 0usize;
        for units in &sequences {
            scan_payloads(&one_wide_string(units));
            compared += 1;
            for split_after in 0..units.len() {
                scan_payloads(&one_wide_string_split(units, split_after));
                compared += 1;
            }
            scan_payloads(&wide_head_compressed_tail(units, b"z"));
            compared += 1;
        }
        assert_eq!(compared, 2_840);
    }

    #[test]
    fn a_framing_defect_after_a_malformed_unit_still_wins() {
        // The first record already holds an unpaired high surrogate; the
        // continuation then ends inside a code unit. The framing refusal is
        // reported, because `String::from_utf16` only ever ran after the walk.
        let mut first = sst_header(1, 1);
        first.extend_from_slice(&3u16.to_le_bytes());
        first.push(0x01);
        first.extend_from_slice(&0xD800u16.to_le_bytes());
        first.extend_from_slice(&0x0041u16.to_le_bytes());
        let second = vec![0x01u8, 0x00];

        assert_eq!(
            scan_payloads(&[first, second]),
            "biff Invalid data: a UTF-16 shared string is split inside a code unit"
        );
    }

    #[test]
    fn invalid_continuation_flags_after_a_malformed_unit_still_win() {
        let mut first = sst_header(1, 1);
        first.extend_from_slice(&3u16.to_le_bytes());
        first.push(0x01);
        first.extend_from_slice(&0xD800u16.to_le_bytes());
        first.extend_from_slice(&0x0041u16.to_le_bytes());
        let second = vec![0x02u8, 0x41, 0x00];

        assert_eq!(
            scan_payloads(&[first, second]),
            "biff Invalid data: invalid shared string continuation flags 0x02"
        );
    }

    #[test]
    fn a_malformed_unit_is_reported_before_a_bad_formatting_run() {
        // `read_characters` ran before `read_formatting_runs` and still does, so
        // the cold path has to report from the same position in the sequence.
        let mut payload = sst_header(1, 1);
        payload.extend_from_slice(&1u16.to_le_bytes());
        payload.push(0x09); // rich text plus the high-byte flag
        payload.extend_from_slice(&1u16.to_le_bytes());
        payload.extend_from_slice(&0xD800u16.to_le_bytes());
        payload.extend_from_slice(&9u16.to_le_bytes()); // a run past the text
        payload.extend_from_slice(&0u16.to_le_bytes());

        assert_eq!(scan_payloads(&[payload]), LOSSY_SURROGATE);
    }

    #[test]
    fn a_bad_formatting_run_is_dropped_and_recorded_when_the_text_is_well_formed() {
        let mut payload = sst_header(1, 1);
        payload.extend_from_slice(&1u16.to_le_bytes());
        payload.push(0x09);
        payload.extend_from_slice(&1u16.to_le_bytes());
        payload.extend_from_slice(&0x0041u16.to_le_bytes());
        payload.extend_from_slice(&9u16.to_le_bytes());
        payload.extend_from_slice(&0u16.to_le_bytes());

        assert_eq!(
            scan_payloads(&[payload.clone()]),
            "ok [(8, 19)] repaired [\"SharedString(FormattingRun)@0=0x9\"]"
        );

        // The eager table keeps the text and drops the run.
        let mut report = ToleranceReport::default();
        let table = SharedStringTable::parse_segments(&[&payload], &Encoding::Utf16Le, &mut report)
            .unwrap();
        assert_eq!(table.strings, ["A"]);
        assert_eq!(table.properties, [None]);
        assert_eq!(report.count(SharedStringDefect::FormattingRun), 1);
    }

    #[test]
    fn out_of_order_formatting_runs_are_dropped_and_the_rest_kept() {
        let mut payload = sst_header(1, 1);
        payload.extend_from_slice(&3u16.to_le_bytes());
        payload.push(0x08); // rich text, compressed
        payload.extend_from_slice(&3u16.to_le_bytes());
        payload.extend_from_slice(b"abc");
        for (character, font) in [(1u16, 5u16), (1, 6), (2, 7)] {
            payload.extend_from_slice(&character.to_le_bytes());
            payload.extend_from_slice(&font.to_le_bytes());
        }
        let mut report = ToleranceReport::default();
        let table = SharedStringTable::parse_segments(&[&payload], &Encoding::Utf16Le, &mut report)
            .unwrap();
        let runs = &table.properties[0].as_ref().unwrap().formatting_runs;
        assert_eq!(
            runs.iter()
                .map(|run| (run.character_index, run.font_index))
                .collect::<Vec<_>>(),
            [(1, 5), (2, 7)]
        );
        assert_eq!(report.total(), 1);
        assert_eq!(report.defects()[0].observed(), 1);
    }

    #[test]
    fn a_phonetic_block_is_still_walked_and_still_validated() {
        // ExtRst is parsed on both paths, so its refusals keep their position
        // after the character data and after the formatting runs.
        let mut payload = sst_header(1, 1);
        payload.extend_from_slice(&1u16.to_le_bytes());
        payload.push(0x05); // ExtRst plus the high-byte flag
        payload.extend_from_slice(&13u32.to_le_bytes()); // shorter than the 14-byte head
        payload.extend_from_slice(&0x0041u16.to_le_bytes());
        payload.extend_from_slice(&[0; 13]);

        assert_eq!(
            scan_payloads(&[payload]),
            "biff Invalid length: expected 14, found 13"
        );
    }

    #[test]
    fn an_empty_string_and_a_compressed_string_still_measure_the_same_span() {
        let mut payload = sst_header(2, 2);
        payload.extend_from_slice(&0u16.to_le_bytes());
        payload.push(0x00);
        payload.extend_from_slice(&2u16.to_le_bytes());
        payload.push(0x00);
        payload.extend_from_slice(b"hi");

        assert_eq!(scan_payloads(&[payload]), "ok [(8, 11), (11, 16)]");
    }

    /// The fixed-width reads take a resident fast path when the field lies
    /// inside one record, and fall through to `read_exact` when it does not.
    /// A formatting run is the only shared-string field that can straddle a
    /// `Continue` boundary — `ensure_current` keeps the header, the rich-text
    /// count and the extension length inside one record — so it is the only
    /// place where the fall-through, and `advance_segment`'s maintenance of the
    /// cursor's logical base, can be exercised from the scan.
    ///
    /// The second string exists to prove the base is still right *after* the
    /// crossing: its `start` has to be the first string's `end`, and both have
    /// to be offsets into the concatenation of the two records.
    #[test]
    fn a_formatting_run_split_across_a_continue_record_still_indexes_exactly() {
        let mut first = sst_header(2, 2);
        first.extend_from_slice(&2u16.to_le_bytes());
        first.push(0x08); // rich text, compressed characters
        first.extend_from_slice(&1u16.to_le_bytes());
        first.extend_from_slice(b"AB");
        first.push(1); // first byte of the run's character_index
        assert_eq!(first.len(), 16);

        let mut second = vec![0, 9, 0]; // its second byte, then font_index 9
        second.extend_from_slice(&2u16.to_le_bytes());
        second.push(0x00);
        second.extend_from_slice(b"CD");
        assert_eq!(second.len(), 8);

        assert_eq!(scan_payloads(&[first, second]), "ok [(8, 19), (19, 24)]");
    }

    pub(super) fn test_data_root() -> PathBuf {
        Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data")
    }

    pub(super) fn collect_xls_fixtures(root: &Path, found: &mut Vec<PathBuf>) {
        let Ok(entries) = std::fs::read_dir(root) else {
            return;
        };
        let mut children: Vec<PathBuf> = entries
            .filter_map(|entry| entry.ok())
            .map(|entry| entry.path())
            .collect();
        children.sort();
        for child in children {
            if child.is_dir() {
                collect_xls_fixtures(&child, found);
            } else if child
                .extension()
                .and_then(|extension| extension.to_str())
                .is_some_and(|extension| {
                    extension.eq_ignore_ascii_case("xls") || extension.eq_ignore_ascii_case("xlt")
                })
            {
                found.push(child);
            }
        }
    }

    /// Returns the byte range of the `SST` record and its `Continue` run inside
    /// a workbook globals substream, framed by hand so that the harness does not
    /// share code with the scan it is checking.
    fn locate_sst(stream: &[u8]) -> Option<(usize, usize)> {
        let mut offset = 0usize;
        let mut start = None;
        while offset + 4 <= stream.len() {
            let kind = u16::from_le_bytes([stream[offset], stream[offset + 1]]);
            let length = usize::from(u16::from_le_bytes([stream[offset + 2], stream[offset + 3]]));
            let end = offset.checked_add(4)?.checked_add(length)?;
            if end > stream.len() {
                return None;
            }
            match (kind, start) {
                (0x00FC, None) => start = Some(offset),
                (0x003C, Some(_)) => {},
                (_, Some(begin)) => return Some((begin, offset)),
                // The globals substream ends at its first EOF; an SST never
                // appears in a worksheet substream.
                (0x000A, None) => return None,
                (_, None) => {},
            }
            offset = end;
        }
        start.map(|begin| (begin, stream.len()))
    }

    pub(super) fn workbook_stream(bytes: Vec<u8>) -> Result<Vec<u8>, String> {
        let file = SharedOleFile::open(
            Arc::new(OwnedSource::new(bytes)),
            litchi_cfb::SharedOleFileLimits::default(),
        )
        .map_err(|error| format!("container: {error}"))?;
        let mut last = String::from("no workbook stream name matched");
        for name in ["Workbook", "Book", "WORKBOOK", "BOOK"] {
            match file.open_stream(&[name]) {
                Ok(stream) => return Ok(stream),
                Err(error) => last = format!("{name}: {error}"),
            }
        }
        Err(last)
    }

    /// The measure-only walk has to reproduce byte-identical `entries` over
    /// every fixture that carries an SST.
    #[test]
    fn every_sst_fixture_indexes_identically_both_ways() {
        let root = test_data_root();
        let mut fixtures = Vec::new();
        collect_xls_fixtures(&root, &mut fixtures);
        assert!(
            fixtures.len() > 100,
            "the XLS corpus should be present, found {}",
            fixtures.len()
        );

        let mut with_sst = 0usize;
        let mut indexed = 0usize;
        let mut refused = 0usize;
        let mut entries_compared = 0usize;
        let mut no_container = Vec::new();
        let mut no_sst = Vec::new();
        let mut refusals = Vec::new();

        for fixture in &fixtures {
            let relative = fixture
                .strip_prefix(&root)
                .unwrap_or(fixture)
                .to_string_lossy()
                .into_owned();
            let Ok(bytes) = std::fs::read(fixture) else {
                no_container.push(format!("{relative}: unreadable"));
                continue;
            };
            let stream = match workbook_stream(bytes) {
                Ok(stream) => stream,
                Err(reason) => {
                    no_container.push(format!("{relative}: {reason}"));
                    continue;
                },
            };
            let Some((begin, end)) = locate_sst(&stream) else {
                no_sst.push(relative);
                continue;
            };
            with_sst += 1;
            let span = &stream[begin..end];
            let Ok(records) = Records::new(span, litchi_biff::Limits::default())
                .and_then(|records| records.collect::<Result<Vec<RecordRef<'_>>, _>>())
            else {
                no_container.push(format!("{relative}: SST span does not reframe"));
                continue;
            };

            let measured = scan_shared_string_records_as::<MeasuredText>(
                &records,
                &mut ToleranceReport::default(),
            );
            let materialized =
                scan_shared_string_records_as::<String>(&records, &mut ToleranceReport::default());
            match (&measured, &materialized) {
                (Ok(left), Ok(right)) => {
                    let left: Vec<(usize, usize)> =
                        left.entries.iter().map(|e| (e.start, e.end)).collect();
                    let right: Vec<(usize, usize)> =
                        right.entries.iter().map(|e| (e.start, e.end)).collect();
                    assert_eq!(left, right, "{relative} indexes differently");
                    entries_compared += left.len();
                    indexed += 1;
                },
                _ => {
                    assert_eq!(
                        describe(&measured),
                        describe(&materialized),
                        "{relative} is refused differently"
                    );
                    refused += 1;
                    refusals.push(format!("{relative}: {}", describe(&measured)));
                },
            }
        }

        println!(
            "sst-differential: fixtures={} with_sst={with_sst} indexed={indexed} refused={refused} entries={entries_compared}",
            fixtures.len()
        );
        for line in &no_container {
            println!("sst-differential: skipped {line}");
        }
        println!("sst-differential: without an SST = {}", no_sst.len());
        for line in &refusals {
            println!("sst-differential: refused {line}");
        }
        assert!(
            indexed >= 100,
            "expected the corpus to index at least 100 SSTs, indexed {indexed}"
        );
    }

    /// FNV-1a over a byte string. Not cryptographic; it only has to notice a
    /// moved offset, and the per-fixture lines the test prints say which one.
    fn fnv1a(bytes: &[u8]) -> u64 {
        let mut hash = 0xcbf2_9ce4_8422_2325u64;
        for byte in bytes {
            hash ^= u64::from(*byte);
            hash = hash.wrapping_mul(0x0000_0100_0000_01b3);
        }
        hash
    }

    /// The SST index over the whole corpus, pinned to the value it had before
    /// the walk was rewritten.
    ///
    /// `every_sst_fixture_indexes_identically_both_ways` proves the two
    /// instantiations of the walk agree with *each other*; it cannot see a
    /// change that moves both. This pins the index itself: every segment
    /// locator and every entry boundary of every fixture, digested per fixture
    /// and then over the corpus. A failure prints the per-fixture digests, so
    /// the fixture that moved is named.
    ///
    /// `CORPUS_DIGEST` is a property of `test-data`, so adding or removing an
    /// XLS fixture changes it legitimately; rerun with `--nocapture` and read
    /// the per-fixture lines before accepting a new value.
    #[test]
    fn the_sst_index_over_the_corpus_is_pinned() {
        // Includes the native corpus under `test-data/microsoft-office`, and
        // POI's two date-windowing workbooks, whose container now opens.
        const CORPUS_DIGEST: u64 = 0x6c93_bbee_f506_bba5;

        let root = test_data_root();
        let mut fixtures = Vec::new();
        collect_xls_fixtures(&root, &mut fixtures);
        assert!(
            fixtures.len() > 100,
            "the XLS corpus should be present, found {}",
            fixtures.len()
        );

        let mut lines = Vec::new();
        for fixture in &fixtures {
            // The digest covers fixture names, so spell them with `/` on
            // every platform.
            let relative = fixture
                .strip_prefix(&root)
                .unwrap_or(fixture)
                .to_string_lossy()
                .replace('\\', "/");
            let Ok(bytes) = std::fs::read(fixture) else {
                continue;
            };
            let Ok(stream) = workbook_stream(bytes) else {
                continue;
            };
            let Some((begin, end)) = locate_sst(&stream) else {
                continue;
            };
            let Ok(records) = Records::new(&stream[begin..end], litchi_biff::Limits::default())
                .and_then(|records| records.collect::<Result<Vec<RecordRef<'_>>, _>>())
            else {
                continue;
            };
            let result = scan_shared_string_records(&records, &mut ToleranceReport::default());
            let detail = match &result {
                Ok(scan) => {
                    let mut detail = String::new();
                    for segment in &scan.segments {
                        detail.push_str(&format!(
                            "s {} {} {}\n",
                            segment.source_offset, segment.logical_offset, segment.len
                        ));
                    }
                    for entry in &scan.entries {
                        detail.push_str(&format!("e {} {}\n", entry.start, entry.end));
                    }
                    format!(
                        "segments={} entries={} body={:016x}",
                        scan.segments.len(),
                        scan.entries.len(),
                        fnv1a(detail.as_bytes())
                    )
                },
                Err(_) => format!("refused={}", describe(&result)),
            };
            lines.push(format!("{relative}: {detail}"));
        }

        let corpus = lines.join("\n");
        let digest = fnv1a(corpus.as_bytes());
        println!("sst-index: fixtures={} digest={digest:#018x}", lines.len());
        for line in &lines {
            println!("sst-index: {line}");
        }
        assert_eq!(
            digest, CORPUS_DIGEST,
            "the SST index over the corpus moved; rerun with --nocapture and compare the per-fixture lines"
        );
    }
}

#[cfg(test)]
mod shared_string_tests {
    use super::*;
    use litchi_biff::{Encoder, Kind, Record as Frame, RecordRef, Records};

    fn record(record_type: u16, data: Vec<u8>) -> Frame {
        let mut encoder = Encoder::new(litchi_biff::Limits::default()).expect("valid BIFF limits");
        encoder
            .push(Kind::from_wire(record_type), &data)
            .expect("test frame fits the BIFF wire limit");
        Frame::open(encoder.finish(), litchi_biff::Limits::default())
            .expect("test frame is complete")
    }

    fn record_refs(records: &[Frame]) -> Vec<RecordRef<'_>> {
        records.iter().map(|record| record.as_ref()).collect()
    }

    fn sst_header(total: u32, unique: u32) -> Vec<u8> {
        let mut data = Vec::new();
        data.extend_from_slice(&total.to_le_bytes());
        data.extend_from_slice(&unique.to_le_bytes());
        data
    }

    #[test]
    fn parses_plain_compressed_and_utf16_strings() {
        let mut data = sst_header(3, 2);
        data.extend_from_slice(&[2, 0, 0, b'A', 0xC0]);
        data.extend_from_slice(&[1, 0, 1, 0x22, 0x6F]);

        let encoding = Encoding::from_codepage(1251).unwrap();
        let table = SharedStringTable::parse(&data, &encoding).unwrap();

        assert_eq!(table.total_count, 3);
        // BIFF8 compressed Unicode supplies an implicit zero high byte; it is
        // not encoded in the workbook CODEPAGE.
        assert_eq!(table.strings, ["AÀ", "漢"]);
        assert_eq!(table.properties, [None, None]);
    }

    #[test]
    fn codepage_construction_and_utf16_decoding_are_strict() {
        assert!(Encoding::from_codepage(437).is_err());
        assert!(Encoding::from_codepage(1201).is_err());
        assert!(Encoding::Utf16Le.decode(b"A").is_err());
    }

    #[test]
    fn an_unsupported_codepage_falls_back_to_windows_1252() {
        for page in [437_u16, 850, 1201, 0xFFFF] {
            let (encoding, fell_back) = Encoding::from_codepage_or_fallback(page);
            assert!(fell_back, "{page}");
            // Windows-1252 is total: every byte decodes.
            assert_eq!(encoding.decode(&[0x41, 0xE9, 0x80]).unwrap(), "Aé€");
        }
        for page in [1200_u16, 1252, 1251] {
            assert!(!Encoding::from_codepage_or_fallback(page).1, "{page}");
        }
    }

    #[test]
    fn ignores_reserved_shared_string_flags() {
        let mut data = sst_header(1, 1);
        data.extend_from_slice(&[1, 0, 0xF2, b'A']);

        let table = SharedStringTable::parse(&data, &Encoding::Utf16Le).unwrap();

        assert_eq!(table.strings, ["A"]);
    }

    #[test]
    fn parses_rich_text_after_the_character_data() {
        let mut data = sst_header(1, 1);
        data.extend_from_slice(&5u16.to_le_bytes());
        data.push(0x08);
        data.extend_from_slice(&2u16.to_le_bytes());
        data.extend_from_slice(b"Hello");
        data.extend_from_slice(&0u16.to_le_bytes());
        data.extend_from_slice(&1u16.to_le_bytes());
        data.extend_from_slice(&2u16.to_le_bytes());
        data.extend_from_slice(&3u16.to_le_bytes());

        let table = SharedStringTable::parse(&data, &Encoding::Utf16Le).unwrap();
        let properties = table.properties[0].as_deref().unwrap();

        assert_eq!(table.strings[0], "Hello");
        assert_eq!(
            properties.formatting_runs,
            [
                SharedStringFormatRun {
                    character_index: 0,
                    font_index: 1,
                },
                SharedStringFormatRun {
                    character_index: 2,
                    font_index: 3,
                },
            ]
        );
    }

    #[test]
    fn repairs_phonetic_surrogates_and_runs() {
        // ExtRst head: reserved, cb, ifnt, options, runs = 2, cch = 2 twice.
        let mut extension = Vec::new();
        for value in [1u16, 26, 7, 10, 2, 2, 2] {
            extension.extend_from_slice(&value.to_le_bytes());
        }
        for unit in [0x3068u16, 0xDC00] {
            extension.extend_from_slice(&unit.to_le_bytes());
        }
        // A valid run, then one whose base index is past the base string.
        for value in [0u16, 0, 1, 1, 9, 1] {
            extension.extend_from_slice(&value.to_le_bytes());
        }
        let mut report = ToleranceReport::default();
        let phonetic = parse_phonetic_string(&extension, 2, 4, &mut report).unwrap();
        assert_eq!(phonetic.text, "と\u{FFFD}");
        assert_eq!(phonetic.runs.len(), 1);
        let found = report
            .defects()
            .iter()
            .map(|entry| (entry.defect(), entry.ordinal(), entry.observed()))
            .collect::<Vec<_>>();
        assert_eq!(
            found,
            [
                (SharedStringDefect::PhoneticSurrogate.into(), 4, 0xDC00),
                (SharedStringDefect::PhoneticRun.into(), 4, 1),
            ]
        );

        // Runs that together overrun the base string are all dropped.
        let mut overrun = extension[..18].to_vec();
        for value in [0u16, 0, 2, 1, 1, 2] {
            overrun.extend_from_slice(&value.to_le_bytes());
        }
        let mut report = ToleranceReport::default();
        let phonetic = parse_phonetic_string(&overrun, 2, 0, &mut report).unwrap();
        assert!(phonetic.runs.is_empty());
        assert_eq!(report.count(SharedStringDefect::PhoneticRun), 1);
        assert_eq!(report.defects()[1].observed(), 2, "the run count");
    }

    #[test]
    fn parses_phonetic_text_and_mappings() {
        let mut extension = Vec::new();
        extension.extend_from_slice(&1u16.to_le_bytes());
        extension.extend_from_slice(&20u16.to_le_bytes());
        extension.extend_from_slice(&7u16.to_le_bytes());
        extension.extend_from_slice(&10u16.to_le_bytes()); // Hiragana + centered
        extension.extend_from_slice(&1u16.to_le_bytes());
        extension.extend_from_slice(&2u16.to_le_bytes());
        extension.extend_from_slice(&2u16.to_le_bytes());
        for character in "とう".encode_utf16() {
            extension.extend_from_slice(&character.to_le_bytes());
        }
        extension.extend_from_slice(&0u16.to_le_bytes());
        extension.extend_from_slice(&0u16.to_le_bytes());
        extension.extend_from_slice(&2u16.to_le_bytes());
        assert_eq!(extension.len(), 24);

        let mut data = sst_header(1, 1);
        data.extend_from_slice(&2u16.to_le_bytes());
        data.push(0x05);
        data.extend_from_slice(&(extension.len() as u32).to_le_bytes());
        for character in "東京".encode_utf16() {
            data.extend_from_slice(&character.to_le_bytes());
        }
        data.extend_from_slice(&extension);

        let table = SharedStringTable::parse(&data, &Encoding::Utf16Le).unwrap();
        let phonetic = table.properties[0]
            .as_deref()
            .unwrap()
            .phonetic
            .as_ref()
            .unwrap();

        assert_eq!(phonetic.font_index, 7);
        assert_eq!(phonetic.phonetic_type, PhoneticType::Hiragana);
        assert_eq!(phonetic.alignment, PhoneticAlignment::Center);
        assert_eq!(phonetic.text, "とう");
        assert_eq!(
            phonetic.runs,
            [PhoneticRun {
                phonetic_text_index: 0,
                base_text_index: 0,
                base_text_length: 2,
            }]
        );
    }

    #[test]
    fn changes_character_width_at_continue_boundaries() {
        let mut first = sst_header(1, 1);
        first.extend_from_slice(&4u16.to_le_bytes());
        first.push(0);
        first.extend_from_slice(b"AB");
        let mut second = vec![1];
        for character in "漢字".encode_utf16() {
            second.extend_from_slice(&character.to_le_bytes());
        }

        let records = [record(0x00FC, first), record(0x003C, second)];
        let refs = record_refs(&records);
        let table = SharedStringTable::parse_from_records(&refs, &Encoding::Utf16Le).unwrap();

        assert_eq!(table.strings, ["AB漢字"]);
    }

    #[test]
    fn joins_compressed_text_across_continue_boundaries() {
        let wide = |text: &str| -> Vec<u8> {
            let units = text.encode_utf16().flat_map(u16::to_le_bytes);
            std::iter::once(1).chain(units).collect()
        };
        for (parts, expected) in [
            (vec![b"\0AB".to_vec(), b"\0CD".to_vec()], "ABCD"),
            (
                vec![b"\0A\xE9".to_vec(), b"\0B".to_vec(), b"\0\xFC".to_vec()],
                "AéBü",
            ),
            (
                vec![
                    b"\0\xE9".to_vec(),
                    wide("漢"),
                    b"\0\xFC".to_vec(),
                    wide("字"),
                ],
                "é漢ü字",
            ),
            (vec![wide("漢"), b"\0A".to_vec(), b"\0B".to_vec()], "漢AB"),
        ] {
            let mut records = Vec::new();
            for (index, part) in parts.iter().enumerate() {
                if index == 0 {
                    let mut first = sst_header(1, 1);
                    let count = expected.encode_utf16().count() as u16;
                    first.extend_from_slice(&count.to_le_bytes());
                    first.extend_from_slice(part);
                    records.push(record(0x00FC, first));
                } else {
                    records.push(record(0x003C, part.clone()));
                }
            }
            let refs = record_refs(&records);
            let table = SharedStringTable::parse_from_records(&refs, &Encoding::Utf16Le).unwrap();
            assert_eq!(table.strings, [expected]);
        }
    }

    #[test]
    fn chained_empty_continuations_return_an_error_instead_of_panicking() {
        let mut first = sst_header(1, 1);
        first.extend_from_slice(&2u16.to_le_bytes());
        first.push(0);
        first.push(b'A');
        let records = [
            record(0x00FC, first),
            record(0x003C, Vec::new()),
            record(0x003C, Vec::new()),
        ];
        let refs = record_refs(&records);

        assert!(matches!(
            SharedStringTable::parse_from_records(&refs, &Encoding::Utf16Le),
            Err(Error::UnexpectedEndOfStream(_))
        ));
    }

    #[test]
    fn reads_formatting_runs_split_across_continue_records() {
        let mut first = sst_header(1, 1);
        first.extend_from_slice(&2u16.to_le_bytes());
        first.push(0x08);
        first.extend_from_slice(&1u16.to_le_bytes());
        first.extend_from_slice(b"AB");
        first.push(1); // first byte of character_index
        let second = vec![0, 9, 0];

        let records = [record(0x00FC, first), record(0x003C, second)];
        let refs = record_refs(&records);
        let table = SharedStringTable::parse_from_records(&refs, &Encoding::Utf16Le).unwrap();

        assert_eq!(
            table.properties[0].as_deref().unwrap().formatting_runs,
            [SharedStringFormatRun {
                character_index: 1,
                font_index: 9,
            }]
        );
    }

    #[test]
    fn rejects_invalid_continue_flags_and_truncated_extensions() {
        let mut first = sst_header(1, 1);
        first.extend_from_slice(&2u16.to_le_bytes());
        first.push(0);
        first.push(b'A');
        let bad_flags = [record(0x00FC, first), record(0x003C, vec![2, b'B'])];
        let bad_refs = record_refs(&bad_flags);
        assert!(SharedStringTable::parse_from_records(&bad_refs, &Encoding::Utf16Le).is_err());

        let mut truncated = sst_header(1, 1);
        truncated.extend_from_slice(&1u16.to_le_bytes());
        truncated.push(0x04);
        truncated.extend_from_slice(&100u32.to_le_bytes());
        truncated.push(b'A');
        assert!(SharedStringTable::parse(&truncated, &Encoding::Utf16Le).is_err());
    }

    #[test]
    fn reads_writer_generated_multirecord_sst() {
        let expected = vec!["a".repeat(9000), "漢".repeat(5000)];
        let mut bytes = Vec::new();
        crate::writer::biff::write_sst(&mut bytes, &expected, 2).unwrap();
        let records: Vec<RecordRef<'_>> = Records::new(&bytes, litchi_biff::Limits::default())
            .expect("valid BIFF limits")
            .collect::<Result<_, _>>()
            .unwrap();

        let table = SharedStringTable::parse_from_records(&records, &Encoding::Utf16Le).unwrap();

        assert_eq!(table.strings, expected);
    }

    #[test]
    fn maps_truncated_shared_frame_errors_at_the_xls_boundary() {
        let truncated = [0xFC, 0x00, 0x04, 0x00, 0x01, 0x02];
        let error = Records::new(&truncated, litchi_biff::Limits::default())
            .expect("valid BIFF limits")
            .next()
            .expect("the malformed input yields one framing error")
            .expect_err("the payload is shorter than its declared length");
        let error = Error::from(error);

        assert!(matches!(
            error,
            Error::InvalidRecord {
                record_type: 0x00FC,
                ..
            }
        ));
    }
}

/// XF (Extended Format) record - cell formatting
#[derive(Debug, Clone)]
#[allow(dead_code, reason = "retained as a BIFF compatibility building block")]
pub struct ExtendedFormat {
    pub font_index: u16,
    pub format_index: u16,
}

#[allow(dead_code, reason = "retained as a BIFF compatibility building block")]
impl ExtendedFormat {
    /// # Errors
    ///
    /// Returns an error if validation, decoding, encoding, or the requested operation fails.
    pub fn parse(data: &[u8]) -> Result<Self> {
        if data.len() < 4 {
            return Err(Error::InvalidLength {
                expected: 4,
                found: data.len(),
            });
        }

        let font_index = binary::read_u16_le_at(data, 0)?;
        let format_index = binary::read_u16_le_at(data, 2)?;

        Ok(ExtendedFormat {
            font_index,
            format_index,
        })
    }
}

/// Cell records
#[derive(Debug, Clone)]
pub enum CellRecord {
    Blank {
        row: u16,
        col: u16,
        xf_index: u16,
    },
    Number {
        row: u16,
        col: u16,
        xf_index: u16,
        value: f64,
    },
    Label {
        row: u16,
        col: u16,
        xf_index: u16,
        value: String,
    },
    BoolErr {
        row: u16,
        col: u16,
        xf_index: u16,
        value: BoolErrValue,
    },
    Rk {
        row: u16,
        col: u16,
        xf_index: u16,
        value: f64,
    },
    LabelSst {
        row: u16,
        col: u16,
        xf_index: u16,
        sst_index: u32,
    },
    Formula {
        row: u16,
        col: u16,
        xf_index: u16,
        value: FormulaValue,
        metadata: crate::formula_metadata::Metadata,
        formula: Vec<u8>,
    },
}

/// What a validated cell record a scan is not keeping still tells its caller.
///
/// A worksheet scan must validate every record it frames, whatever it does with
/// it, but a selected-cell query reads only two things out of a record that is
/// not the target: where it sits, and which `XF` it names — validated for every
/// record, so that a malformed cell format is refused wherever it is. Six bytes
/// and no drop glue, against an 88-byte [`CellRecord`] that may own a `String`
/// and a `Vec<u8>`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct MeasuredCell {
    pub(crate) row: u16,
    pub(crate) col: u16,
    pub(crate) xf_index: u16,
}

/// Fixed-width values the worksheet can store without a full `CellRecord`.
#[derive(Clone, Copy)]
pub(crate) enum ScalarValue {
    Blank,
    Number(f64),
    Rk(f64),
    Shared(u32),
}

#[derive(Debug, Clone)]
pub enum BoolErrValue {
    Bool(bool),
    Error(u8),
}

#[derive(Debug, Clone)]
pub enum FormulaValue {
    Number(f64),
    /// String value stored in the immediately following BIFF String record.
    StringPending,
    String(String),
    Bool(bool),
    Error(u8),
    /// BIFF FormulaValue byte1=03: a saved blank string, not an absent cache.
    Empty,
}

// fAlwaysCalc alone also describes a calculated volatile formula. Tag
// only our pending values in the four unused bytes of the inline empty
// string. Excel overwrites those bytes when it saves a calculated result.
// The last byte is the low option byte, with only fAlwaysCalc set.
pub(crate) const PENDING_RESULT: [u8; 9] = *b"\x03\0LCHI\xff\xff\x01";

pub(crate) fn formula_is_pending(payload: &[u8]) -> bool {
    payload.len() >= 15 && payload[6..14] == PENDING_RESULT[..8] && payload[14] & 1 != 0
}

/// Whether a `Formula` payload stores the recalculation placeholder some
/// producers write in front of a `String` record that holds the result.
///
/// [MS-XLS] 2.5.133 has a `String` follow a `Formula` only when the cached
/// value is the string marker (`byte1` 0x00, `fExprO` 0xFFFF). The producers
/// observed in real workbooks instead cache the number 0.0 (eight zero
/// bytes), request recalculation in the option flags (bit 0x0001
/// `fAlwaysCalc`, or bit 0x0002 that those producers set), and write the
/// formula's text result in the `String` that follows. Excel recalculates
/// such a formula on load and LibreOffice then shows that text, so a reader
/// takes the `String` as the cached result only in exactly this form; Apache
/// POI notes that Excel ignores an extra `String` after any other `Formula`.
pub(crate) fn formula_has_recalculation_placeholder(payload: &[u8]) -> bool {
    payload.len() >= 16
        && payload[6..14] == [0; 8]
        && u16::from_le_bytes([payload[14], payload[15]]) & 0x0003 != 0
}

impl CellRecord {
    #[must_use]
    pub fn row(&self) -> u16 {
        match self {
            CellRecord::Blank { row, .. } => *row,
            CellRecord::Number { row, .. } => *row,
            CellRecord::Label { row, .. } => *row,
            CellRecord::BoolErr { row, .. } => *row,
            CellRecord::Rk { row, .. } => *row,
            CellRecord::LabelSst { row, .. } => *row,
            CellRecord::Formula { row, .. } => *row,
        }
    }

    #[must_use]
    pub fn col(&self) -> u16 {
        match self {
            CellRecord::Blank { col, .. } => *col,
            CellRecord::Number { col, .. } => *col,
            CellRecord::Label { col, .. } => *col,
            CellRecord::BoolErr { col, .. } => *col,
            CellRecord::Rk { col, .. } => *col,
            CellRecord::LabelSst { col, .. } => *col,
            CellRecord::Formula { col, .. } => *col,
        }
    }

    /// # Errors
    ///
    /// Returns an error if validation, decoding, encoding, or the requested operation fails.
    pub fn parse(record_type: u16, data: &[u8], encoding: &Encoding) -> Result<Self> {
        match record_type {
            0x0204 | 0x00d6 => Self::parse_label(data, encoding), // Label
            0x0006 => Self::parse_formula(data),                  // Formula
            0x0205 => Self::parse_bool_err(data),
            _ => Self::parse_scalar(record_type, data).map(Self::from_scalar),
        }
    }

    fn from_scalar(
        (MeasuredCell { row, col, xf_index }, value): (MeasuredCell, ScalarValue),
    ) -> Self {
        match value {
            ScalarValue::Blank => Self::Blank { row, col, xf_index },
            ScalarValue::Number(value) => Self::Number {
                row,
                col,
                xf_index,
                value,
            },
            ScalarValue::Rk(value) => Self::Rk {
                row,
                col,
                xf_index,
                value,
            },
            ScalarValue::Shared(sst_index) => Self::LabelSst {
                row,
                col,
                xf_index,
                sst_index,
            },
        }
    }

    /// The worksheet needs only the header and scalar payload, even when
    /// the cell is later stored beside formulas or inline strings.
    #[inline]
    pub(crate) fn parse_scalar(
        record_type: u16,
        data: &[u8],
    ) -> Result<(MeasuredCell, ScalarValue)> {
        Ok(match record_type {
            0x0201 => (Self::measure_fixed(data, 6)?, ScalarValue::Blank),
            0x0203 => (
                Self::measure_fixed(data, 14)?,
                ScalarValue::Number(binary::read_f64_le_at(data, 6)?),
            ),
            0x027E => (
                Self::measure_fixed(data, 10)?,
                ScalarValue::Rk(utils::rk_to_f64(binary::read_u32_le_at(data, 6)?)),
            ),
            0x00FD => (
                Self::measure_fixed(data, 10)?,
                ScalarValue::Shared(binary::read_u32_le_at(data, 6)?),
            ),
            _ => {
                return Err(Error::InvalidRecord {
                    record_type,
                    message: "Unknown cell record type".to_string(),
                });
            },
        })
    }

    /// Run every check [`CellRecord::parse`] runs, without building the record.
    ///
    /// A selected-cell query frames every cell record on the worksheet and
    /// keeps one. For the others it needs only a position and an XF index to
    /// validate, yet the `String` a `Label` transcodes and the `Vec<u8>` a
    /// `Formula` copies are allocated, moved through an 88-byte enum and freed.
    /// This is the shared-string table's measure-only instantiation applied to
    /// those records: the same refusals, in the same order, with the same
    /// messages, and no allocation.
    ///
    /// It is not a second parser. Each kind's checks are the *same* code the
    /// materializing parse runs — [`Self::cell_head`] for the five fixed-width
    /// kinds, `utils::measure_string_record` and `parse_string_record_lossy` over
    /// one shared framing for `Label`, and `formula_metadata::measure_record` over
    /// `frame_record`/`check_token_stream` for `Formula`.
    pub(crate) fn measure(
        record_type: u16,
        data: &[u8],
        encoding: &Encoding,
    ) -> Result<MeasuredCell> {
        match record_type {
            0x0201 => Self::measure_fixed(data, 6),  // Blank
            0x0203 => Self::measure_fixed(data, 14), // Number
            0x0204 | 0x00d6 => Self::measure_label(data, encoding), // Label
            0x0205 => Self::measure_fixed(data, 8),  // BoolErr
            0x027E => Self::measure_fixed(data, 10), // RK
            0x00FD => Self::measure_fixed(data, 10), // LabelSst
            0x0006 => Self::measure_formula(data),   // Formula
            _ => Err(Error::InvalidRecord {
                record_type,
                message: "Unknown cell record type".to_string(),
            }),
        }
    }

    /// Validates the complete packed range before yielding its cells.
    pub(crate) fn parse_mul_rk(data: &[u8]) -> Result<impl Iterator<Item = Self> + '_> {
        Ok(Self::rk_cells(data)?.map(Self::from_scalar))
    }

    pub(crate) fn rk_cells(
        data: &[u8],
    ) -> Result<impl Iterator<Item = (MeasuredCell, ScalarValue)> + '_> {
        let (row, first_col, count) = Self::packed_cell_range(data, 6, "MulRk")?;
        let items = &data[4..4 + count * 6];
        Ok((first_col..).zip(items.as_chunks::<6>().0).map(
            move |(col, &[xf_lo, xf_hi, a, b, c, d])| {
                (
                    MeasuredCell {
                        row,
                        col,
                        xf_index: u16::from_le_bytes([xf_lo, xf_hi]),
                    },
                    ScalarValue::Rk(utils::rk_to_f64(u32::from_le_bytes([a, b, c, d]))),
                )
            },
        ))
    }

    /// Validates the complete packed range before yielding its cells.
    pub(crate) fn packed_blanks(data: &[u8]) -> Result<(u16, u16, &[[u8; 2]])> {
        let (row, first_col, count) = Self::packed_cell_range(data, 2, "MulBlank")?;
        Ok((row, first_col, data[4..4 + count * 2].as_chunks::<2>().0))
    }

    pub(crate) fn parse_mul_blank(data: &[u8]) -> Result<impl Iterator<Item = Self> + '_> {
        let (row, first_col, formats) = Self::packed_blanks(data)?;
        Ok(Self::blank_cells(row, first_col, formats).map(Self::from_scalar))
    }

    pub(crate) fn blank_cells(
        row: u16,
        first_col: u16,
        formats: &[[u8; 2]],
    ) -> impl Iterator<Item = (MeasuredCell, ScalarValue)> + '_ {
        (first_col..).zip(formats).map(move |(col, &xf)| {
            (
                MeasuredCell {
                    row,
                    col,
                    xf_index: u16::from_le_bytes(xf),
                },
                ScalarValue::Blank,
            )
        })
    }

    /// Visits the validated cells in a `MulRk` record without constructing a
    /// [`CellRecord`] for cells the caller will discard.
    ///
    /// The packed record has the same `(row, column, XF)` identity as the
    /// expanded `Rk` records, and its RK payload is infallibly decoded after
    /// [`Self::packed_cell_range`] has checked the complete record.  A query
    /// can therefore validate the whole packed record through
    /// [`MeasuredCell`] and materialize only a selected cell.
    pub(crate) fn visit_mul_rk_measured(
        data: &[u8],
        mut visitor: impl FnMut(MeasuredCell, u32),
    ) -> Result<()> {
        let (row, first_col, count) = Self::packed_cell_range(data, 6, "MulRk")?;
        for index in 0..count {
            let offset = 4 + index * 6;
            let xf_index = binary::read_u16_le_at(data, offset)?;
            let value = binary::read_u32_le_at(data, offset + 2)?;
            visitor(
                MeasuredCell {
                    row,
                    col: first_col + utils::truncate_usize_to_u16(index),
                    xf_index,
                },
                value,
            );
        }
        Ok(())
    }

    /// Visits the validated identities in a `MulBlank` record without
    /// constructing a [`CellRecord`] for cells the caller will discard.
    pub(crate) fn visit_mul_blank_measured(
        data: &[u8],
        mut visitor: impl FnMut(MeasuredCell),
    ) -> Result<()> {
        let (row, first_col, count) = Self::packed_cell_range(data, 2, "MulBlank")?;
        for index in 0..count {
            visitor(MeasuredCell {
                row,
                col: first_col + utils::truncate_usize_to_u16(index),
                xf_index: binary::read_u16_le_at(data, 4 + index * 2)?,
            });
        }
        Ok(())
    }

    fn packed_cell_range(
        data: &[u8],
        item_size: usize,
        record_name: &str,
    ) -> Result<(u16, u16, usize)> {
        let Some(items_size) = data.len().checked_sub(6) else {
            return Err(Error::InvalidLength {
                expected: 6 + item_size * 2,
                found: data.len(),
            });
        };
        if items_size % item_size != 0 {
            return Err(Error::InvalidData(format!(
                "{record_name} payload does not contain whole packed cells"
            )));
        }
        let count = items_size / item_size;
        if !(2..=256).contains(&count) {
            return Err(Error::InvalidData(format!(
                "{record_name} contains {count} cells; expected 2 through 256"
            )));
        }

        let row = binary::read_u16_le_at(data, 0)?;
        let first_col = binary::read_u16_le_at(data, 2)?;
        let last_col = binary::read_u16_le_at(data, data.len() - 2)?;
        let expected_last = first_col
            .checked_add(utils::truncate_usize_to_u16(count - 1))
            .ok_or_else(|| Error::InvalidData(format!("{record_name} column overflow")))?;
        if first_col > 254 || last_col != expected_last || last_col > 255 {
            return Err(Error::InvalidData(format!(
                "{record_name} column range {first_col}..={last_col} does not match {count} cells"
            )));
        }
        Ok((row, first_col, count))
    }

    /// The `(row, col, ixfe)` header every fixed-width cell record opens with,
    /// behind the one length check that makes the three reads infallible.
    ///
    /// `expected` is the record kind's own minimum payload, so this is the
    /// complete set of checks for `Blank`, `Number`, `BoolErr`, `RK` and
    /// `LabelSst`: everything after it is an in-bounds read of a fixed field.
    /// Both the materializing parse and [`CellRecord::measure`] reach it, so
    /// neither can drift from the other in which payload lengths it refuses.
    // Each caller knows the minimum length. Inline the check so the
    // worksheet can read the three fields without copying a tuple back
    // from a separate header parser.
    #[inline(always)]
    fn cell_head(data: &[u8], expected: usize) -> Result<(u16, u16, u16)> {
        if data.len() < expected {
            return Err(Error::InvalidLength {
                expected,
                found: data.len(),
            });
        }

        Ok((
            binary::read_u16_le_at(data, 0)?,
            binary::read_u16_le_at(data, 2)?,
            binary::read_u16_le_at(data, 4)?,
        ))
    }

    /// For a well-framed `Label` record whose text holds an unpaired UTF-16
    /// surrogate, the cell's row, column, and first unpaired code unit: the
    /// context of the [`crate::EncodingDefect::LabelSurrogate`] repair the
    /// lossy decode applies. `None` for every other record.
    pub(crate) fn label_unpaired_surrogate(
        record_type: u16,
        data: &[u8],
    ) -> Option<(u16, u16, u16)> {
        if !matches!(record_type, 0x0204 | 0x00d6) || data.len() < 8 {
            return None;
        }
        let unit = utils::string_record_unpaired_surrogate(&data[6..])?;
        let row = u16::from_le_bytes([data[0], data[1]]);
        let col = u16::from_le_bytes([data[2], data[3]]);
        Some((row, col, unit))
    }

    #[inline]
    fn measure_fixed(data: &[u8], expected: usize) -> Result<MeasuredCell> {
        let (row, col, xf_index) = Self::cell_head(data, expected)?;
        Ok(MeasuredCell { row, col, xf_index })
    }

    fn measure_label(data: &[u8], _encoding: &Encoding) -> Result<MeasuredCell> {
        let (row, col, xf_index) = Self::cell_head(data, 8)?;
        utils::measure_string_record(&data[6..])?;

        Ok(MeasuredCell { row, col, xf_index })
    }

    fn measure_formula(data: &[u8]) -> Result<MeasuredCell> {
        let (row, col, xf_index) = crate::formula_metadata::measure_record(data)?;
        Ok(MeasuredCell { row, col, xf_index })
    }

    fn parse_label(data: &[u8], _encoding: &Encoding) -> Result<Self> {
        let (row, col, xf_index) = Self::cell_head(data, 8)?;
        // An unpaired surrogate decodes to U+FFFD; the worksheet scan records
        // it through `label_unpaired_surrogate`.
        let value = utils::parse_string_record_lossy(&data[6..])?;

        Ok(CellRecord::Label {
            row,
            col,
            xf_index,
            value,
        })
    }

    fn parse_bool_err(data: &[u8]) -> Result<Self> {
        let (row, col, xf_index) = Self::cell_head(data, 8)?;
        let value = if data[7] == 0 {
            BoolErrValue::Bool(data[6] != 0)
        } else {
            BoolErrValue::Error(data[6])
        };

        Ok(CellRecord::BoolErr {
            row,
            col,
            xf_index,
            value,
        })
    }

    fn parse_formula(data: &[u8]) -> Result<Self> {
        let parsed = crate::formula_metadata::parse_record(data)?;
        Ok(CellRecord::Formula {
            row: parsed.row,
            col: parsed.col,
            xf_index: parsed.xf_index,
            value: parsed.value,
            metadata: parsed.metadata,
            formula: parsed.formula,
        })
    }

    /// Parses a Formula and reports its stale `fShrFmla` flag, preserved in
    /// the metadata when `preserve` holds and ignored otherwise.
    pub(crate) fn parse_formula_reporting_defect(
        data: &[u8],
        preserve: bool,
    ) -> Result<(Self, Option<crate::formula_metadata::FlagDefect>)> {
        let (parsed, defect) = crate::formula_metadata::parse_record_reporting(data, preserve)?;
        Ok((
            CellRecord::Formula {
                row: parsed.row,
                col: parsed.col,
                xf_index: parsed.xf_index,
                value: parsed.value,
                metadata: parsed.metadata,
                formula: parsed.formula,
            },
            defect,
        ))
    }
}

#[cfg(test)]
mod packed_cell_tests {
    use super::*;

    #[test]
    fn expands_mul_rk_into_individual_numeric_cells() {
        let mut data = Vec::new();
        data.extend_from_slice(&7u16.to_le_bytes());
        data.extend_from_slice(&3u16.to_le_bytes());
        data.extend_from_slice(&1u16.to_le_bytes());
        data.extend_from_slice(&((42u32 << 2) | 0x02).to_le_bytes());
        data.extend_from_slice(&2u16.to_le_bytes());
        data.extend_from_slice(&((1234u32 << 2) | 0x03).to_le_bytes());
        data.extend_from_slice(&4u16.to_le_bytes());

        let cells: Vec<_> = CellRecord::parse_mul_rk(&data).unwrap().collect();

        assert!(matches!(
            cells[0],
            CellRecord::Rk {
                row: 7,
                col: 3,
                xf_index: 1,
                value: 42.0
            }
        ));
        assert!(matches!(
            cells[1],
            CellRecord::Rk {
                row: 7,
                col: 4,
                xf_index: 2,
                value
            } if value == 12.34
        ));
    }

    #[test]
    fn expands_mul_blank_and_rejects_inconsistent_ranges() {
        let mut data = Vec::new();
        data.extend_from_slice(&9u16.to_le_bytes());
        data.extend_from_slice(&5u16.to_le_bytes());
        data.extend_from_slice(&11u16.to_le_bytes());
        data.extend_from_slice(&12u16.to_le_bytes());
        data.extend_from_slice(&6u16.to_le_bytes());

        let cells: Vec<_> = CellRecord::parse_mul_blank(&data).unwrap().collect();
        assert!(matches!(
            cells.as_slice(),
            [
                CellRecord::Blank {
                    row: 9,
                    col: 5,
                    xf_index: 11
                },
                CellRecord::Blank {
                    row: 9,
                    col: 6,
                    xf_index: 12
                }
            ]
        ));

        let last_column_offset = data.len() - 2;
        data[last_column_offset..].copy_from_slice(&7u16.to_le_bytes());
        assert!(CellRecord::parse_mul_blank(&data).is_err());
    }

    #[test]
    fn measured_packed_cells_match_the_expanded_cells() {
        let mut rk = Vec::new();
        rk.extend_from_slice(&7u16.to_le_bytes());
        rk.extend_from_slice(&3u16.to_le_bytes());
        rk.extend_from_slice(&1u16.to_le_bytes());
        rk.extend_from_slice(&((42u32 << 2) | 0x02).to_le_bytes());
        rk.extend_from_slice(&2u16.to_le_bytes());
        rk.extend_from_slice(&((1234u32 << 2) | 0x03).to_le_bytes());
        rk.extend_from_slice(&4u16.to_le_bytes());

        let mut measured = Vec::new();
        CellRecord::visit_mul_rk_measured(&rk, |cell, value| {
            measured.push((cell, value));
        })
        .unwrap();
        assert_eq!(
            measured,
            vec![
                (
                    MeasuredCell {
                        row: 7,
                        col: 3,
                        xf_index: 1,
                    },
                    (42u32 << 2) | 0x02,
                ),
                (
                    MeasuredCell {
                        row: 7,
                        col: 4,
                        xf_index: 2,
                    },
                    (1234u32 << 2) | 0x03,
                ),
            ]
        );

        let mut blank = Vec::new();
        blank.extend_from_slice(&9u16.to_le_bytes());
        blank.extend_from_slice(&5u16.to_le_bytes());
        blank.extend_from_slice(&11u16.to_le_bytes());
        blank.extend_from_slice(&12u16.to_le_bytes());
        blank.extend_from_slice(&6u16.to_le_bytes());

        let mut measured = Vec::new();
        CellRecord::visit_mul_blank_measured(&blank, |cell| measured.push(cell)).unwrap();
        assert_eq!(
            measured,
            vec![
                MeasuredCell {
                    row: 9,
                    col: 5,
                    xf_index: 11,
                },
                MeasuredCell {
                    row: 9,
                    col: 6,
                    xf_index: 12,
                },
            ]
        );
    }

    #[test]
    fn formula_uses_declared_token_length() {
        let mut data = Vec::new();
        data.extend_from_slice(&1u16.to_le_bytes());
        data.extend_from_slice(&2u16.to_le_bytes());
        data.extend_from_slice(&3u16.to_le_bytes());
        data.extend_from_slice(&4.5f64.to_le_bytes());
        data.extend_from_slice(&0u16.to_le_bytes());
        data.extend_from_slice(&0u32.to_le_bytes());
        data.extend_from_slice(&3u16.to_le_bytes());
        data.extend_from_slice(&[0x1E, 0x2A, 0x00]);

        let formula = CellRecord::parse(0x0006, &data, &Encoding::Utf16Le).unwrap();

        assert!(matches!(
            formula,
            CellRecord::Formula {
                value: FormulaValue::Number(4.5),
                formula,
                ..
            } if formula == [0x1E, 0x2A, 0x00]
        ));
    }
}

/// The measure-only cell walk against the materializing parse.
///
/// Every test here prices one property of [`CellRecord::measure`]: it refuses
/// exactly what [`CellRecord::parse`] refuses, with the same message, in the
/// same order, and it agrees on the position, the XF index and the
/// pending-`String` flag of everything it accepts. The corpus differential is
/// the oracle used for the same pattern on the shared-string table.
#[cfg(test)]
mod cell_measure_tests {
    use super::sst_measure_tests::{collect_xls_fixtures, test_data_root, workbook_stream};
    use super::*;

    /// The seven single-cell record kinds a source-backed scan routes through
    /// `CellRecord::parse`, which are exactly the kinds `CellRecord::measure`
    /// accepts. `MulRk` and `MulBlank` are not here: they expand through
    /// `visit_mul_*` and never reach either function.
    const CELL_KINDS: [u16; 7] = [0x0006, 0x0201, 0x0203, 0x0204, 0x0205, 0x027E, 0x00FD];

    /// How the two paths describe one payload, so that agreement is compared as
    /// strings and a divergence names itself.
    fn describe_parse(result: &Result<CellRecord>) -> String {
        match result {
            Ok(record) => format!(
                "ok row={} col={} xf={}",
                record.row(),
                record.col(),
                cell_xf(record),
            ),
            Err(error) => format!("err {error}"),
        }
    }

    fn describe_measure(result: &Result<MeasuredCell>) -> String {
        match result {
            Ok(measured) => format!(
                "ok row={} col={} xf={}",
                measured.row, measured.col, measured.xf_index
            ),
            Err(error) => format!("err {error}"),
        }
    }

    fn cell_xf(record: &CellRecord) -> u16 {
        match record {
            CellRecord::Blank { xf_index, .. }
            | CellRecord::Number { xf_index, .. }
            | CellRecord::Label { xf_index, .. }
            | CellRecord::BoolErr { xf_index, .. }
            | CellRecord::Rk { xf_index, .. }
            | CellRecord::LabelSst { xf_index, .. }
            | CellRecord::Formula { xf_index, .. } => *xf_index,
        }
    }

    /// Runs both paths over one payload and asserts they agree.
    fn agree(kind: u16, payload: &[u8], context: &str) {
        let encoding = Encoding::Utf16Le;
        let parsed = CellRecord::parse(kind, payload, &encoding);
        let measured = CellRecord::measure(kind, payload, &encoding);
        assert_eq!(
            describe_measure(&measured),
            describe_parse(&parsed),
            "{context}: kind {kind:#06x} diverges on {payload:02x?}"
        );
    }

    /// The falsification criterion for this change: over every cell record in
    /// every worksheet substream of every fixture, the measure-only walk has to
    /// reach the same verdict as the materializing parse.
    #[test]
    fn every_fixture_cell_record_measures_identically() {
        let root = test_data_root();
        let mut fixtures = Vec::new();
        collect_xls_fixtures(&root, &mut fixtures);
        assert!(
            fixtures.len() > 100,
            "the XLS corpus should be present, found {}",
            fixtures.len()
        );

        let mut walked = 0usize;
        let mut compared = 0usize;
        let mut refused = 0usize;
        let mut skipped = Vec::new();
        let mut by_kind = std::collections::BTreeMap::new();

        for fixture in &fixtures {
            let relative = fixture
                .strip_prefix(&root)
                .unwrap_or(fixture)
                .to_string_lossy()
                .into_owned();
            let Ok(bytes) = std::fs::read(fixture) else {
                skipped.push(format!("{relative}: unreadable"));
                continue;
            };
            let stream = match workbook_stream(bytes) {
                Ok(stream) => stream,
                Err(reason) => {
                    skipped.push(format!("{relative}: {reason}"));
                    continue;
                },
            };
            walked += 1;

            // Framed by hand, so the harness shares no code with the scan it
            // checks. Every substream is walked, not only the worksheets: a
            // cell record is a cell record wherever it sits.
            let mut offset = 0usize;
            while offset + 4 <= stream.len() {
                let kind = u16::from_le_bytes([stream[offset], stream[offset + 1]]);
                let length =
                    usize::from(u16::from_le_bytes([stream[offset + 2], stream[offset + 3]]));
                let Some(end) = offset.checked_add(4).and_then(|at| at.checked_add(length)) else {
                    break;
                };
                if end > stream.len() {
                    break;
                }
                if CELL_KINDS.contains(&kind) {
                    let payload = &stream[offset + 4..end];
                    let encoding = Encoding::Utf16Le;
                    let parsed = CellRecord::parse(kind, payload, &encoding);
                    if parsed.is_err() {
                        refused += 1;
                    }
                    agree(kind, payload, &relative);
                    compared += 1;
                    *by_kind.entry(kind).or_insert(0usize) += 1;
                }
                offset = end;
            }
        }

        println!(
            "cell-differential: fixtures={} walked={walked} records={compared} refused={refused}",
            fixtures.len()
        );
        for (kind, count) in &by_kind {
            println!("cell-differential: kind {kind:#06x} = {count}");
        }
        for line in &skipped {
            println!("cell-differential: skipped {line}");
        }
        // 67,422 at the time of writing. A corpus census taken outside this
        // crate counted the same records and agreed exactly on the four
        // kinds that live only in worksheet substreams: 14,854 `Formula`, 6
        // `Label`, 500 `BoolErr` and 4,359 `RK`.
        assert!(
            compared > 60_000,
            "expected the corpus to carry more than 60,000 cell records, compared {compared}"
        );
        // Every kind the scan routes must actually be exercised, or the
        // differential is silently narrower than it claims.
        for kind in CELL_KINDS {
            assert!(
                by_kind.contains_key(&kind),
                "no fixture carries a {kind:#06x} record; the differential does not cover it"
            );
        }
    }

    /// Mutating one byte at a time inside real payloads reaches refusals the
    /// corpus does not contain on its own.
    #[test]
    fn mutated_cell_payloads_are_refused_identically() {
        let root = test_data_root();
        let mut fixtures = Vec::new();
        collect_xls_fixtures(&root, &mut fixtures);

        let mut mutations = 0usize;
        let mut refusals = 0usize;
        let mut kinds = std::collections::BTreeSet::new();

        for fixture in fixtures.iter().take(40) {
            let Ok(bytes) = std::fs::read(fixture) else {
                continue;
            };
            let Ok(stream) = workbook_stream(bytes) else {
                continue;
            };
            let mut offset = 0usize;
            let mut seen = 0usize;
            while offset + 4 <= stream.len() && seen < 64 {
                let kind = u16::from_le_bytes([stream[offset], stream[offset + 1]]);
                let length =
                    usize::from(u16::from_le_bytes([stream[offset + 2], stream[offset + 3]]));
                let Some(end) = offset.checked_add(4).and_then(|at| at.checked_add(length)) else {
                    break;
                };
                if end > stream.len() {
                    break;
                }
                if CELL_KINDS.contains(&kind) {
                    seen += 1;
                    let _ = kinds.insert(kind);
                    let payload = stream[offset + 4..end].to_vec();
                    // Truncation reaches every length check.
                    for keep in 0..payload.len().min(28) {
                        agree(kind, &payload[..keep], "truncated");
                        if CellRecord::parse(kind, &payload[..keep], &Encoding::Utf16Le).is_err() {
                            refusals += 1;
                        }
                        mutations += 1;
                    }
                    // Byte flips reach the flag, count and token checks.
                    for at in 0..payload.len().min(28) {
                        for bit in [0x01u8, 0x80, 0xFF] {
                            let mut mutated = payload.clone();
                            mutated[at] ^= bit;
                            agree(kind, &mutated, "flipped");
                            if CellRecord::parse(kind, &mutated, &Encoding::Utf16Le).is_err() {
                                refusals += 1;
                            }
                            mutations += 1;
                        }
                    }
                }
                offset = end;
            }
        }

        println!(
            "cell-mutation: mutations={mutations} refusals={refusals} kinds={}",
            kinds.len()
        );
        assert!(mutations > 10_000, "too few mutations: {mutations}");
        assert!(
            refusals > 1_000,
            "the mutations should reach real refusals, reached {refusals}"
        );
    }

    /// A `Label` whose characters are UTF-16 with an unpaired high surrogate
    /// decodes lossily on both paths, and the scan locates the repair.
    #[test]
    fn a_lone_surrogate_label_decodes_lossily_on_both_paths() {
        let mut payload = vec![1, 0, 2, 0, 3, 0]; // row, col, ixfe
        payload.extend_from_slice(&2u16.to_le_bytes()); // cch
        payload.push(0x01); // fHighByte
        payload.extend_from_slice(&0x0041u16.to_le_bytes());
        payload.extend_from_slice(&0xD800u16.to_le_bytes());

        let measured = CellRecord::measure(0x0204, &payload, &Encoding::Utf16Le)
            .expect("the lossy decode accepts every code unit sequence");
        assert_eq!((measured.row, measured.col, measured.xf_index), (1, 2, 3));
        let CellRecord::Label { value, .. } =
            CellRecord::parse(0x0204, &payload, &Encoding::Utf16Le).unwrap()
        else {
            panic!("a Label parses to a Label");
        };
        assert_eq!(value, "A\u{FFFD}");
        assert_eq!(
            CellRecord::label_unpaired_surrogate(0x0204, &payload),
            Some((1, 2, 0xD800))
        );

        // A well-formed label, and any other record kind, reports nothing.
        payload[11] = 0x00;
        payload[12] = 0x00;
        assert_eq!(CellRecord::label_unpaired_surrogate(0x0204, &payload), None);
        assert_eq!(CellRecord::label_unpaired_surrogate(0x0203, &payload), None);
    }

    /// Every surrogate-pair shape, so that neither path accepts a string the
    /// other refuses. A high half must be followed by a low half; a low half
    /// alone is unpaired; a valid pair is accepted.
    #[test]
    fn every_two_unit_label_agrees_with_the_materializing_parse() {
        let interesting = [
            0x0041u16, 0x00FF, 0xD7FF, 0xD800, 0xDBFF, 0xDC00, 0xDFFF, 0xE000, 0xFFFD,
        ];
        let mut cases = 0usize;
        for first in interesting {
            for second in interesting {
                let mut payload = vec![7, 0, 9, 0, 11, 0];
                payload.extend_from_slice(&2u16.to_le_bytes());
                payload.push(0x01);
                payload.extend_from_slice(&first.to_le_bytes());
                payload.extend_from_slice(&second.to_le_bytes());
                agree(0x0204, &payload, "two-unit label");
                cases += 1;
            }
        }
        assert_eq!(cases, interesting.len() * interesting.len());
    }

    /// A compressed `Label` never fails the decode, so the measure path must
    /// accept exactly what the framing accepts.
    #[test]
    fn a_compressed_label_measures_without_decoding() {
        let mut payload = vec![0, 0, 0, 0, 0, 0];
        payload.extend_from_slice(&3u16.to_le_bytes());
        payload.push(0x00);
        payload.extend_from_slice(b"abc");
        agree(0x0204, &payload, "compressed label");

        // One byte short of the declared characters.
        agree(
            0x0204,
            &payload[..payload.len() - 1],
            "compressed label short",
        );
    }

    /// Six `Formula` refusals that live at or past the token bounds, each
    /// reached by a payload built for it, plus the two payload shapes that are
    /// accepted — a one-token stream, and the empty token stream a
    /// string-valued `Formula` is allowed. This pins the measure path's
    /// substitution of `validate_formula_extra` for `retain_formula_extra` to
    /// produce the same verdict in the same position.
    #[test]
    fn formula_refusals_keep_their_position_on_the_measure_path() {
        fn formula(tokens: &[u8], flags: u16, extra: &[u8], value: [u8; 8]) -> Vec<u8> {
            let mut payload = vec![4, 0, 5, 0, 6, 0];
            payload.extend_from_slice(&value);
            payload.extend_from_slice(&flags.to_le_bytes());
            payload.extend_from_slice(&0u32.to_le_bytes());
            payload.extend_from_slice(&(tokens.len() as u16).to_le_bytes());
            payload.extend_from_slice(tokens);
            payload.extend_from_slice(extra);
            payload
        }
        let number = [0u8, 0, 0, 0, 0, 0, 0xF0, 0x3F];
        let pending = [0u8, 0, 0, 0, 0, 0, 0xFF, 0xFF];

        // Accepted: a one-token stream with no suffix.
        agree(0x0006, &formula(&[0x1E, 0x2A, 0x00], 0, &[], number), "ok");
        // `Formula token stream cannot be empty`.
        agree(0x0006, &formula(&[], 0, &[], number), "empty tokens");
        // A string-valued Formula with no tokens is the one legal empty stream.
        agree(0x0006, &formula(&[], 0, &[], pending), "pending");
        // `Formula ancillary bytes require a token stream`.
        agree(
            0x0006,
            &formula(&[], 0, &[0xAA], pending),
            "extra without tokens",
        );
        // `Formula flags contain reserved bits`.
        agree(
            0x0006,
            &formula(&[0x1E, 0x2A, 0x00], 0xFFFF, &[], number),
            "reserved flags",
        );
        // A stale `fShrFmla` on a complete token stream is ignored.
        agree(
            0x0006,
            &formula(&[0x1E, 0x2A, 0x00], 0x0008, &[], number),
            "shared without PtgExp",
        );
        // `Formula RgbExtra has trailing or unowned bytes`.
        agree(
            0x0006,
            &formula(&[0x1E, 0x2A, 0x00], 0, &[0xAA, 0xBB], number),
            "unowned extra",
        );
        // Token length past the payload.
        let mut truncated = formula(&[0x1E, 0x2A, 0x00], 0, &[], number);
        truncated[20] = 0xFF;
        agree(0x0006, &truncated, "token length past the payload");
    }

    /// An unknown record kind is refused identically, which is what keeps the
    /// scan's `_ =>` arm honest if a kind is ever added to one match and not
    /// the other.
    #[test]
    fn an_unknown_kind_is_refused_identically() {
        agree(0x00BD, &[0; 32], "MulRk is not a single-cell kind");
        agree(0x0000, &[0; 32], "kind zero");
    }
}

#[cfg(test)]
mod bof_metadata_tests {
    use super::{BiffVersion, BofRecord};
    #[test]
    fn substream_type_is_independent_of_producer_build_and_date_mode() {
        for build in [0u16, 1, 0x4f5a, u16::MAX] {
            for kind in [0x0005u16, 0x0010, 0x0020, 0x0040] {
                let mut bytes = vec![0, 6];
                bytes.extend_from_slice(&kind.to_le_bytes());
                bytes.extend_from_slice(&build.to_le_bytes());
                let bof = BofRecord::parse(&bytes).unwrap();
                assert_eq!(bof.version, BiffVersion::Biff8);
                assert_eq!(bof.substream_type, kind);
            }
        }
        assert_eq!(BofRecord::parse(&[0, 6, 5, 0]).unwrap().substream_type, 5);
        assert!(matches!(
            BofRecord::parse(&[0, 6, 5]),
            Err(crate::Error::InvalidLength {
                expected: 4,
                found: 3
            })
        ));
    }
}

#[cfg(test)]
mod dimensions_tests {
    use super::DimensionsRecord;

    fn biff8_dimensions(last_row: u32, last_column: u16) -> Vec<u8> {
        let mut data = vec![0; 14];
        data[4..8].copy_from_slice(&last_row.to_le_bytes());
        data[10..12].copy_from_slice(&last_column.to_le_bytes());
        data
    }

    #[test]
    fn accepts_the_xls_exclusive_grid_boundary() {
        let dimensions = DimensionsRecord::parse(&biff8_dimensions(65_536, 256)).unwrap();
        assert_eq!(dimensions.last_row, 65_536);
        assert_eq!(dimensions.last_col, 256);
    }

    #[test]
    fn rejects_unbounded_row_and_column_extents() {
        for data in [biff8_dimensions(u32::MAX, 1), biff8_dimensions(1, 257)] {
            assert!(DimensionsRecord::parse(&data).is_err());
        }
    }
}
