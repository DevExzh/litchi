//! Reading Excel 4.0 worksheets and Excel 5.0/95 workbooks.
//!
//! A pre-BIFF8 record stream is read in one linear pass into the typed
//! workbook description of [`crate::writer::book`]. That description is
//! written as an in-memory BIFF8 image and opened by the BIFF8 reader, so
//! every read surface of [`crate::Package`] serves a legacy file the way it
//! serves a BIFF8 one. The package keeps the original bytes: an unedited
//! save publishes them unchanged and every change is refused with
//! [`crate::Error::ReadOnly`].
//!
//! Every buffer whose size follows from the input is charged against the
//! source's aggregate byte limit before it is allocated.

mod cells;
pub(crate) mod formulas;
pub(crate) mod sheet;
mod styles;
#[cfg(test)]
mod tests;

use crate::error::{EncryptionKind, Error, LimitKind, Result};
use crate::leniency::ToleranceReport;
use crate::records::BiffVersion;
use crate::writer::book::{Book, Finding};
use litchi_biff::{Limits, RecordRef, Records};

/// `BOF` in BIFF5 and later.
const BOF_BIFF5: u16 = 0x0809;
/// `BOF` in BIFF4.
const BOF_BIFF4: u16 = 0x0409;
/// `BOF` in BIFF3.
const BOF_BIFF3: u16 = 0x0209;
/// `BOF` in BIFF2.
const BOF_BIFF2: u16 = 0x0009;
/// `EOF`.
const EOF: u16 = 0x000A;
/// `FILEPASS`.
const FILEPASS: u16 = 0x002F;
/// `BOF.dt` of a workbook globals substream.
const DT_GLOBALS: u16 = 0x0005;
/// `BOF.dt` of a worksheet (or dialog sheet).
const DT_WORKSHEET: u16 = 0x0010;
/// `BOF.dt` values whose substream this reader does not read.
const DT_CHART: u16 = 0x0020;
const DT_MACRO: u16 = 0x0040;
const DT_WORKSPACE: u16 = 0x0100;

/// A pre-BIFF8 file, described for messages: "an Excel 5.0/95 workbook" or
/// "an Excel 4.0 worksheet".
pub(crate) const fn described(version: BiffVersion) -> &'static str {
    match version {
        BiffVersion::Biff2 => "an Excel 2.x worksheet",
        BiffVersion::Biff3 => "an Excel 3.0 worksheet",
        BiffVersion::Biff4 => "an Excel 4.0 worksheet",
        BiffVersion::Biff5 => "an Excel 5.0/95 workbook",
        BiffVersion::Biff8 => "an Excel 97-2003 workbook",
    }
}

/// What bytes that begin with a pre-BIFF8 `BOF` record (no compound file)
/// hold.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum BareStream {
    /// An Excel 4.0 worksheet, which this crate reads.
    Excel4Worksheet,
    /// A pre-BIFF8 stream this crate recognizes but does not read: Excel
    /// 2.x and 3.0 files, and Excel 4.0 workbooks, charts and macro sheets.
    Unsupported(BiffVersion),
}

/// Classify bytes that begin with a pre-BIFF8 `BOF` record, or `None` when
/// they do not begin with one. The `BOF` payload and the next record header
/// must be within `bytes`; 24 bytes are enough to decide.
pub(crate) fn classify_bare_stream(bytes: &[u8]) -> Option<BareStream> {
    let header = bytes.get(..8)?;
    let kind = u16::from_le_bytes([header[0], header[1]]);
    let length = usize::from(u16::from_le_bytes([header[2], header[3]]));
    let version = match kind {
        BOF_BIFF2 => BiffVersion::Biff2,
        BOF_BIFF3 => BiffVersion::Biff3,
        BOF_BIFF4 => BiffVersion::Biff4,
        _ => return None,
    };
    if !(4..=16).contains(&length) {
        return None;
    }
    // The BOF payload fits, and a plausible record header follows it: every
    // stream holds at least one more record (its EOF).
    let next = bytes.get(4 + length..8 + length)?;
    if usize::from(u16::from_le_bytes([next[2], next[3]])) > litchi_biff::MAX_RECORD_BYTES {
        return None;
    }
    let dt = u16::from_le_bytes([header[6], header[7]]);
    if !matches!(dt, DT_WORKSHEET | DT_CHART | DT_MACRO | DT_WORKSPACE) {
        return None;
    }
    Some(if version == BiffVersion::Biff4 && dt == DT_WORKSHEET {
        BareStream::Excel4Worksheet
    } else {
        BareStream::Unsupported(version)
    })
}

/// Whether a workbook stream's first record is an Excel 5.0/95 globals
/// `BOF`: version 0x0500 in an 8-byte payload.
pub(crate) fn is_biff5_globals(prefix: &[u8]) -> bool {
    prefix.len() >= 8
        && u16::from_le_bytes([prefix[0], prefix[1]]) == BOF_BIFF5
        && u16::from_le_bytes([prefix[2], prefix[3]]) < 16
        && u16::from_le_bytes([prefix[4], prefix[5]]) == 0x0500
}

/// The legacy identity a package opened from a pre-BIFF8 file retains.
#[derive(Debug)]
pub(crate) struct LegacyOrigin {
    pub(crate) version: BiffVersion,
    /// The original file bytes, published by an unedited save.
    pub(crate) bytes: Vec<u8>,
    /// What the read repaired or did not carry into the workbook model.
    pub(crate) report: ToleranceReport,
    /// The notes of each sheet. They have no author, which the BIFF8 image
    /// cannot hold, so they are kept here instead of in that image.
    pub(crate) notes: Vec<Vec<crate::sheet_features::Note>>,
    pub(crate) pivot_table_count: usize,
    pub(crate) omissions: Omissions,
}

pub(crate) use crate::upgrade::Change as Class;

/// Content missing from the compatibility workbook. Keep a fixed number of
/// groups even if a stream contains more repairs than the tolerance report
/// retains. The first record in each group supplies the source location.
#[derive(Debug, Default)]
pub(crate) struct Omissions([Option<crate::upgrade::Record>; 13]);

impl Omissions {
    fn record(
        &mut self,
        class: Class,
        defect: crate::Defect,
        offset: usize,
        observed: u32,
        count: u32,
    ) {
        let group = match class {
            Class::FormulaText => 0,
            Class::DefinedNames => 1,
            Class::EmbeddedChart => 2,
            Class::DrawingObjects => 3,
            Class::RichTextRuns => 4,
            Class::VbaProject => 5,
            Class::SheetPosition => 6,
            // BOUNDSHEET sheet types and BOF substream types differ. Keep
            // chart, macro and other tabs separate for each carrying record.
            Class::SheetContent => match observed {
                2 | 0x20 => 7,
                1 | 6 | 0x40 => 8,
                _ => 9,
            },
            Class::UnlistedSubstream => match observed {
                0x20 => 10,
                0x40 => 11,
                _ => 12,
            },
            _ => return,
        };
        let record = self.0[group].get_or_insert_with(|| crate::upgrade::Record {
            change: class,
            description: defect.description(),
            offset,
            record_type: defect.record_type(),
            observed,
            count: 0,
        });
        record.count = record.count.saturating_add(count);
    }

    pub(crate) fn records(&self) -> impl Iterator<Item = &crate::upgrade::Record> {
        self.0.iter().flatten()
    }
}

impl Class {
    /// The Excel 5.0/95 defect, or `None` for the classes only an Excel 4.0
    /// worksheet produces.
    pub(crate) fn biff5(self) -> Option<crate::biff5::Defect> {
        use crate::biff5::Defect;
        Some(match self {
            Self::FormulaText
            | Self::FormulaName
            | Self::FormulaExternal
            | Self::MacroFormula
            | Self::SharedFormula => Defect::FormulaText,
            Self::MissingStringResult => Defect::MissingStringResult,
            Self::NonFiniteNumber => Defect::NonFiniteNumber,
            Self::SubnormalOrNegativeZero => Defect::SubnormalOrNegativeZero,
            Self::DefinedNames => Defect::DefinedNames,
            Self::EmbeddedChart => Defect::EmbeddedChart,
            Self::DrawingObjects
            | Self::Picture
            | Self::OleObject
            | Self::Control
            | Self::ObjectMacro => Defect::DrawingObjects,
            Self::RichTextRuns => Defect::RichTextRuns,
            Self::TextDecoding => Defect::TextDecoding,
            Self::CodePage => Defect::CodePage,
            Self::CellSelection => Defect::CellSelection,
            Self::ActiveCell => Defect::ActiveCell,
            Self::ViewFlags | Self::WindowSettings => Defect::ViewFlags,
            Self::PageSetupFields => Defect::PageSetupFields,
            Self::PaperSize => Defect::PaperSize,
            Self::FontFamily => Defect::FontFamily,
            Self::FontName => Defect::FontName,
            Self::FontReference => Defect::FontReference,
            Self::NumberFormatReference => Defect::NumberFormatReference,
            Self::XfReference => Defect::XfReference,
            Self::OtherRecord => Defect::OtherRecord,
            Self::DuplicateCell => Defect::DuplicateCell,
            Self::MalformedRecord => Defect::MalformedRecord,
            Self::TrailingData => Defect::TrailingData,
            Self::Biff8Limit => Defect::Biff8Limit,
            Self::FormatIdentifier => Defect::FormatIdentifier,
            Self::SheetContent | Self::ChartSheet | Self::MacroSheet => Defect::SheetContent,
            Self::SheetPosition => Defect::SheetPosition,
            Self::UnlistedSubstream => Defect::UnlistedSubstream,
            Self::SheetName => Defect::SheetName,
            Self::NoVisibleSheet => Defect::NoVisibleSheet,
            Self::HiddenTab => Defect::HiddenTab,
            Self::VbaProject => Defect::VbaProject,
            Self::UsedAttributeFlags => return None,
        })
    }

    /// The Excel 4.0 defect, or `None` for the classes only a workbook
    /// (sheet catalog, Visual Basic project) produces.
    pub(crate) fn biff4(self) -> Option<crate::biff4::Defect> {
        use crate::biff4::Defect;
        Some(match self {
            Self::FormulaText
            | Self::FormulaName
            | Self::FormulaExternal
            | Self::MacroFormula
            | Self::SharedFormula => Defect::FormulaText,
            Self::MissingStringResult => Defect::MissingStringResult,
            Self::NonFiniteNumber => Defect::NonFiniteNumber,
            Self::SubnormalOrNegativeZero => Defect::SubnormalOrNegativeZero,
            Self::DefinedNames => Defect::DefinedNames,
            Self::EmbeddedChart => Defect::EmbeddedChart,
            Self::DrawingObjects
            | Self::Picture
            | Self::OleObject
            | Self::Control
            | Self::ObjectMacro => Defect::DrawingObjects,
            Self::RichTextRuns => Defect::RichTextRuns,
            Self::TextDecoding => Defect::TextDecoding,
            Self::CodePage => Defect::CodePage,
            Self::CellSelection => Defect::CellSelection,
            Self::ActiveCell => Defect::ActiveCell,
            Self::ViewFlags | Self::WindowSettings => Defect::ViewFlags,
            Self::PageSetupFields => Defect::PageSetupFields,
            Self::PaperSize => Defect::PaperSize,
            Self::FontFamily => Defect::FontFamily,
            Self::FontName => Defect::FontName,
            Self::FontReference => Defect::FontReference,
            Self::NumberFormatReference => Defect::NumberFormatReference,
            Self::XfReference => Defect::XfReference,
            Self::OtherRecord => Defect::OtherRecord,
            Self::DuplicateCell => Defect::DuplicateCell,
            Self::MalformedRecord => Defect::MalformedRecord,
            Self::TrailingData => Defect::TrailingData,
            Self::Biff8Limit => Defect::Biff8Limit,
            Self::UsedAttributeFlags => Defect::UsedAttributeFlags,
            Self::FormatIdentifier
            | Self::SheetContent
            | Self::ChartSheet
            | Self::MacroSheet
            | Self::SheetPosition
            | Self::UnlistedSubstream
            | Self::SheetName
            | Self::NoVisibleSheet
            | Self::HiddenTab
            | Self::VbaProject => return None,
        })
    }
}

/// What one tallied class costs the budget: its tree node.
const TALLY_ENTRY_CHARGE: usize = 64;

/// The stream-wide byte budget decoded content is charged against.
pub(crate) struct Budget {
    used: u64,
    maximum: u64,
}

impl Budget {
    pub(crate) fn new(maximum: usize) -> Self {
        Self {
            used: 0,
            maximum: u64::try_from(maximum).unwrap_or(u64::MAX),
        }
    }

    /// The bytes charged so far.
    pub(crate) fn used(&self) -> u64 {
        self.used
    }

    /// Charge `bytes` before they are allocated.
    pub(crate) fn charge(&mut self, bytes: usize) -> Result<()> {
        let observed = self
            .used
            .saturating_add(u64::try_from(bytes).unwrap_or(u64::MAX));
        if observed > self.maximum {
            return Err(Error::Limit {
                kind: LimitKind::AggregateBytes,
                observed,
                maximum: self.maximum,
            });
        }
        self.used = observed;
        Ok(())
    }
}

/// Reserve room for one more element after charging its size.
pub(crate) fn reserve_one<T>(
    budget: &mut Budget,
    items: &mut Vec<T>,
    resource: &'static str,
) -> Result<()> {
    budget.charge(size_of::<T>())?;
    items
        .try_reserve(1)
        .map_err(|_error| Error::Allocation(resource))
}

/// The state of one legacy read: the grammar, the decoding page, the budget
/// and the defects recorded so far.
pub(crate) struct Reading {
    pub(crate) version: BiffVersion,
    page: litchi_codepage::Mbcs,
    pub(crate) budget: Budget,
    pub(crate) audit: Option<Box<crate::upgrade::Audit>>,
    report: ToleranceReport,
    omissions: Omissions,
    pivot_table_count: usize,
    /// Classes recorded once per substream: the first offset and a count,
    /// keyed by class and, for [`Class::OtherRecord`], the record type.
    tally: std::collections::BTreeMap<(Class, u16), (usize, u32)>,
}

impl Reading {
    pub(crate) fn new(version: BiffVersion, budget: Budget) -> Self {
        Self {
            version,
            page: litchi_codepage::Mbcs::WINDOWS_1252,
            budget,
            audit: None,
            report: ToleranceReport::default(),
            omissions: Omissions::default(),
            tally: std::collections::BTreeMap::new(),
            pivot_table_count: 0,
        }
    }

    pub(crate) fn for_upgrade(version: BiffVersion, budget: Budget) -> Self {
        Self {
            audit: Some(Box::default()),
            ..Self::new(version, budget)
        }
    }

    /// Record one occurrence of `class` at `offset` with `observed`.
    pub(crate) fn record(&mut self, class: Class, offset: usize, observed: u32) {
        let count = if class == Class::UsedAttributeFlags {
            observed
        } else {
            1
        };
        self.record_count(class, offset, observed, count);
    }

    fn record_count(&mut self, class: Class, offset: usize, observed: u32, count: u32) {
        if let Some(audit) = &mut self.audit {
            audit.record(&mut self.budget, class, offset, observed, count);
        }
        let defect = if self.version == BiffVersion::Biff4 {
            class.biff4().map(crate::Defect::Biff4)
        } else {
            class.biff5().map(crate::Defect::Biff5)
        };
        if let Some(defect) = defect {
            self.report
                .record(defect, u32::try_from(offset).unwrap_or(u32::MAX), observed);
            if self.audit.is_none() {
                self.omissions
                    .record(class, defect, offset, observed, count);
            }
        }
    }

    /// Record a class reported once per substream, with its count.
    pub(crate) fn note(&mut self, class: Class, offset: usize) -> Result<()> {
        self.note_keyed(class, 0, offset)
    }

    /// Record a record type this reader does not interpret, once per
    /// substream and record type.
    pub(crate) fn note_record(&mut self, kind: u16, offset: usize) -> Result<()> {
        self.note_keyed(Class::OtherRecord, kind, offset)
    }

    fn note_keyed(&mut self, class: Class, key: u16, offset: usize) -> Result<()> {
        if let Some(entry) = self.tally.get_mut(&(class, key)) {
            entry.1 = entry.1.saturating_add(1);
            return Ok(());
        }
        // A new entry is one more tree node.
        self.budget.charge(TALLY_ENTRY_CHARGE)?;
        self.tally.insert((class, key), (offset, 1));
        Ok(())
    }

    /// Flush the substream's tallied classes into the report.
    pub(crate) fn end_substream(&mut self) {
        for ((class, key), (offset, count)) in std::mem::take(&mut self.tally) {
            let observed = if class == Class::OtherRecord {
                u32::from(key)
            } else {
                count
            };
            self.record_count(class, offset, observed, count);
        }
    }

    /// Record a record this reader interprets but found malformed.
    pub(crate) fn malformed(&mut self, kind: u16, offset: usize) {
        self.record(Class::MalformedRecord, offset, u32::from(kind));
    }

    /// Select the code page a `CODEPAGE` record names.
    pub(crate) fn set_codepage(&mut self, data: &[u8], offset: usize) {
        let Some(raw) = read_u16(data, 0) else {
            self.malformed(0x0042, offset);
            return;
        };
        // Excel 2.x-4.0 wrote 0x8000 for Mac Roman and 0x8001 for
        // Windows-1252.
        let codepage = match raw {
            0x8000 => 10000,
            0x8001 => 1252,
            other => other,
        };
        match litchi_codepage::Mbcs::require(u32::from(codepage)) {
            Ok(page) => self.page = page,
            Err(_) => {
                self.record(Class::CodePage, offset, u32::from(raw));
                self.page = litchi_codepage::Mbcs::WINDOWS_1252;
            },
        }
    }

    /// Decode 8-bit text in the file's code page; bytes the page does not
    /// map become U+FFFD and are recorded as [`Class::TextDecoding`].
    pub(crate) fn text(&mut self, bytes: &[u8], offset: usize) -> Result<String> {
        // A code page decodes one byte to at most three UTF-8 bytes.
        self.budget.charge(bytes.len().saturating_mul(3))?;
        let mut text = String::new();
        text.try_reserve(bytes.len())
            .map_err(|_error| Error::Allocation("decoding legacy text"))?;
        match self.page.decode(bytes) {
            Ok(decoded) => text.push_str(&decoded),
            Err(_) => {
                self.record(Class::TextDecoding, offset, 1);
                text.push_str(&self.page.decode_lossy(bytes));
            },
        }
        Ok(text)
    }

    /// Text stored as a one-byte length and that many bytes at `at`.
    pub(crate) fn short_text(
        &mut self,
        data: &[u8],
        at: usize,
        offset: usize,
    ) -> Result<Option<String>> {
        let Some(&length) = data.get(at) else {
            return Ok(None);
        };
        let Some(raw) = data.get(at + 1..at + 1 + usize::from(length)) else {
            return Ok(None);
        };
        self.text(raw, offset).map(Some)
    }

    /// Text stored as a two-byte length and that many bytes at `at`.
    pub(crate) fn long_text(
        &mut self,
        data: &[u8],
        at: usize,
        offset: usize,
    ) -> Result<Option<String>> {
        let Some(length) = read_u16(data, at) else {
            return Ok(None);
        };
        let Some(raw) = data.get(at + 2..at + 2 + usize::from(length)) else {
            return Ok(None);
        };
        self.text(raw, offset).map(Some)
    }

    pub(crate) fn into_report(self) -> ToleranceReport {
        self.report
    }
}

pub(crate) fn read_u16(data: &[u8], at: usize) -> Option<u16> {
    let bytes = data.get(at..at.checked_add(2)?)?;
    Some(u16::from_le_bytes([bytes[0], bytes[1]]))
}

pub(crate) fn read_f64(data: &[u8], at: usize) -> Option<f64> {
    let bytes = data.get(at..at.checked_add(8)?)?;
    let mut raw = [0_u8; 8];
    raw.copy_from_slice(bytes);
    Some(f64::from_le_bytes(raw))
}

/// The records of `stream`, framed under the default BIFF limits.
pub(crate) fn records(stream: &[u8]) -> Result<Records<'_>> {
    Records::new(stream, Limits::default()).map_err(Error::from)
}

/// The next record of a substream, or an error when the stream ends first.
pub(crate) fn next_record<'a>(
    records: &mut Records<'a>,
    context: &'static str,
) -> Result<RecordRef<'a>> {
    match records.next() {
        None => Err(Error::Eof(context)),
        Some(Ok(record)) => Ok(record),
        // A record cut short by the end of the stream (or of a worksheet's
        // window) means the substream does not end there either.
        Some(Err(
            litchi_biff::Error::TruncatedHeader { .. }
            | litchi_biff::Error::TruncatedPayload { .. },
        )) => Err(Error::Eof(context)),
        Some(Err(error)) => Err(Error::from(error)),
    }
}

/// The refusal of a `FILEPASS` record.
pub(crate) fn encrypted(version: BiffVersion) -> Error {
    Error::UnsupportedEncryption(EncryptionKind::LegacyXor(version))
}

/// A legacy file lowered to a BIFF8 workbook description, with the notes of
/// each sheet kept apart.
pub(crate) struct Lowered {
    pub(crate) book: Book,
    pub(crate) report: ToleranceReport,
    pub(crate) omissions: Omissions,
    pub(crate) notes: Vec<Vec<crate::sheet_features::Note>>,
    pub(crate) pivot_table_count: usize,
    /// The bytes the read charged against the aggregate limit.
    pub(crate) charged: u64,
}

impl Lowered {
    fn new(mut book: Book, reading: Reading) -> Self {
        let charged = reading.budget.used();
        let pivot_table_count = reading.pivot_table_count;
        let report = reading.report;
        let omissions = reading.omissions;
        let notes = book
            .sheets
            .iter_mut()
            .map(|sheet| {
                std::mem::take(&mut sheet.notes)
                    .into_iter()
                    .map(|note| crate::sheet_features::Note {
                        row: u16::try_from(note.row).unwrap_or(u16::MAX),
                        column: u16::try_from(note.column).unwrap_or(u16::MAX),
                        author: None,
                        text: note.text,
                        visible: false,
                        object_id: 0,
                    })
                    .collect()
            })
            .collect();
        Self {
            book,
            report,
            omissions,
            notes,
            charged,
            pivot_table_count,
        }
    }
}

/// Read an Excel 5.0/95 `Book` stream.
pub(crate) fn lower_biff5(stream: &[u8], max_bytes: usize, has_vba: bool) -> Result<Lowered> {
    let mut reading = Reading::new(BiffVersion::Biff5, Budget::new(max_bytes));
    let book = sheet::read_workbook(&mut reading, stream)?;
    if has_vba {
        reading.record(Class::VbaProject, 0, 1);
    }
    Ok(Lowered::new(book, reading))
}

/// Read an Excel 4.0 worksheet file.
pub(crate) fn lower_biff4(bytes: &[u8], max_bytes: usize) -> Result<Lowered> {
    let mut reading = Reading::new(BiffVersion::Biff4, Budget::new(max_bytes));
    let book = sheet::read_single_worksheet(&mut reading, bytes)?;
    Ok(Lowered::new(book, reading))
}

/// Append the repairs the BIFF8 reader made while reading the internal copy
/// of a legacy file. The classes the translation validates against the
/// original records (and records itself) are left out; any other entry
/// cannot be located in the original file, so its ordinal and observed
/// value are zeroed.
pub(crate) fn absorb_copy_report(report: &mut ToleranceReport, copy: &ToleranceReport) {
    use crate::leniency::{CellFormatDefect, Defect, FormattingDefect, WorksheetDefect};
    for entry in copy.defects() {
        let validated = matches!(
            entry.defect(),
            Defect::Worksheet(WorksheetDefect::SelectionActiveCell | WorksheetDefect::PaperSize)
                | Defect::CellFormat(
                    CellFormatDefect::NumberFormatReference
                        | CellFormatDefect::FormatIdentifier
                        | CellFormatDefect::FontReference
                        | CellFormatDefect::XfReference
                )
                | Defect::Formatting(
                    FormattingDefect::FontFamily | FormattingDefect::FontNameEmpty
                )
        );
        if !validated {
            report.record(entry.defect(), 0, 0);
        }
    }
}

/// Record the writer's decisions about content BIFF8 cannot hold, each as
/// [`Class::Biff8Limit`] against the sheet it concerns (zero for the
/// workbook).
pub(crate) fn record_findings(
    version: BiffVersion,
    report: &mut ToleranceReport,
    findings: &[Finding],
) {
    use crate::writer::book::Location;
    let mut reading = Reading::new(version, Budget::new(0));
    for finding in findings {
        let location = match finding {
            Finding::Shortened { location, .. }
            | Finding::LimitDropped { location, .. }
            | Finding::FormulaNotEncoded { location, .. }
            | Finding::Refused { location, .. } => Some(*location),
            Finding::FeatureFormulaNotEncoded { sheet, .. } => Some(Location::Sheet(*sheet)),
            Finding::NameNotEncoded { .. }
            | Finding::PaletteApproximated
            | Finding::PropertiesNotWritten => None,
        };
        let sheet = match location {
            Some(
                Location::Sheet(sheet)
                | Location::Cell { sheet, .. }
                | Location::Column { sheet, .. },
            ) => sheet,
            _ => 0,
        };
        reading.record(Class::Biff8Limit, sheet, 1);
    }
    report.absorb(reading.into_report());
}
