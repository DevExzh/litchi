//! Explicit conversion of an Excel 4.0 worksheet or Excel 5.0/95 workbook to BIFF8.

use crate::legacy::{self, Budget, Reading};
use crate::package::{Error, Result};
use crate::records::BiffVersion;
use crate::writer::book::{self, Book, Value};
use crate::{OpenOptions, Package};
use std::collections::BTreeMap;
use std::io::Cursor;

/// A decision made while translating a pre-BIFF8 record.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
#[non_exhaustive]
pub enum Change {
    /// The cell retains its stored result when its formula cannot be translated.
    FormulaText,
    /// A formula referred to a legacy defined-name or external-name index.
    FormulaName,
    /// A formula referred to an external workbook or an omitted worksheet.
    FormulaExternal,
    /// A macro-sheet function or assignment retains only its stored result.
    MacroFormula,
    /// At least one member of a shared formula group retained only its cached value.
    SharedFormula,
    /// A missing formula string result was replaced with empty text.
    MissingStringResult,
    /// A non-finite cell value was replaced with the Excel number error.
    NonFiniteNumber,
    /// A subnormal number or negative zero was written as zero.
    SubnormalOrNegativeZero,
    /// Source defined names were omitted.
    DefinedNames,
    /// An embedded chart substream was omitted.
    EmbeddedChart,
    /// Worksheet drawing records were omitted.
    DrawingObjects,
    /// A picture or image payload was omitted.
    Picture,
    /// A picture with an OLE link or embedded-object formula was omitted.
    OleObject,
    /// A worksheet form control was omitted.
    Control,
    /// A macro assigned to a drawing object was omitted.
    ObjectMacro,
    /// Rich-text cell formatting runs were omitted.
    RichTextRuns,
    /// Undecodable text contained replacement characters.
    TextDecoding,
    /// An unsupported code page used the Windows-1252 fallback.
    CodePage,
    /// An inactive pane selection was omitted.
    CellSelection,
    /// A selection retained an active cell outside its range.
    ActiveCell,
    /// Worksheet view flags were omitted.
    ViewFlags,
    /// Some print settings lacked a writer representation.
    PageSetupFields,
    /// A printer-specific paper identifier was retained.
    PaperSize,
    /// An invalid font family was normalized.
    FontFamily,
    /// An empty font name required the default face.
    FontName,
    /// A missing font reference used the default font.
    FontReference,
    /// A missing number-format reference used General.
    NumberFormatReference,
    /// An invalid XF reference used the default cell format.
    XfReference,
    /// An unhandled record type was omitted.
    OtherRecord,
    /// A later stored cell replaced an earlier cell at the same position.
    DuplicateCell,
    /// A malformed source record was skipped.
    MalformedRecord,
    /// Trailing data after the last EOF was omitted.
    TrailingData,
    /// A writer limit affected the workbook representation.
    Biff8Limit,
    /// An XF uses its own attributes where the source specified inheritance.
    UsedAttributeFlags,
    /// A custom number format used an invalid or repeated identifier.
    FormatIdentifier,
    /// A non-worksheet substream was omitted.
    SheetContent,
    /// A chart sheet retains its name, position and visibility as an empty worksheet.
    ChartSheet,
    /// A macro sheet or Visual Basic module retains its tab as an empty worksheet.
    MacroSheet,
    /// Geometry and display settings of a workbook window were normalized.
    WindowSettings,
    /// A sheet catalog entry did not point to a readable worksheet.
    SheetPosition,
    /// A substream had no matching sheet catalog entry.
    UnlistedSubstream,
    /// A worksheet needed a valid, unique BIFF8 name.
    SheetName,
    /// The first remaining worksheet was made visible.
    NoVisibleSheet,
    /// The active or first visible tab moved to a visible worksheet.
    HiddenTab,
    /// The source VBA project was omitted.
    VbaProject,
}

/// Occurrences of one translation decision. Unhandled record types and omitted
/// sheet types have separate entries. Offsets refer to the original BIFF stream.
#[derive(Debug, Clone, PartialEq, Eq)]
#[non_exhaustive]
pub struct Record {
    /// The decision made by the reader.
    pub change: Change,
    /// Description of the record decision in the source BIFF grammar.
    pub description: &'static str,
    /// Offset of the first carrying record.
    pub offset: usize,
    /// The source record type, when identifiable.
    pub record_type: Option<u16>,
    /// The observed value of the first occurrence, as in the legacy tolerance report.
    pub observed: u32,
    /// Total occurrences, including those beyond the read tolerance report's retention limit.
    pub count: u32,
}

/// Fidelity information accompanying a newly written BIFF8 workbook.
#[derive(Debug, Default)]
#[non_exhaustive]
pub struct Report {
    /// Source record decisions, grouped by kind.
    pub records: Vec<Record>,
    /// Omitted top-level compound-file streams and storages, by original name.
    pub omitted_entries: Vec<String>,
    /// Decisions made by the BIFF8 writer, including cell and style limits.
    pub writer_findings: Vec<book::Finding>,
    /// Text cell values translated from the source code page to BIFF8 Unicode strings.
    pub text_cells: u64,
    /// Cell formulas encoded in the BIFF8 grammar.
    pub formulas: u64,
    /// Legacy font definitions translated.
    pub fonts: usize,
    /// Legacy XF definitions translated.
    pub cell_formats: usize,
    /// Legacy custom number format definitions translated.
    pub number_formats: usize,
    /// Workbook and worksheet protection settings (including legacy password verifiers) carried.
    pub protected_objects: u64,
    /// Cells whose authorless note needed the BIFF8 neutral author.
    pub normalized_notes: Vec<book::Location>,
    /// Worksheets with inactive password or protection fields the writer omitted.
    pub inactive_protection: Vec<usize>,
}

/// One new, editable BIFF8 package and its fidelity report.
#[derive(Debug)]
#[non_exhaustive]
pub struct Upgraded {
    /// The workbook to publish to a separate destination.
    pub package: Package,
    /// The translations and losses observed during this upgrade.
    pub report: Report,
}

/// Aggregate decisions independently of the bounded diagnostic sample on an ordinary read.
/// Only record and sheet kinds, never arbitrary producer values, discriminate groups.
#[derive(Default)]
pub(crate) struct Audit {
    pub(crate) formulas: legacy::formulas::Formulas,
    records: BTreeMap<(Change, u16), Record>,
    error: Option<crate::Error>,
    pub(crate) report: Report,
}

impl Audit {
    pub(crate) fn record(
        &mut self,
        budget: &mut Budget,
        change: Change,
        offset: usize,
        observed: u32,
        count: u32,
    ) {
        use std::collections::btree_map::Entry;
        let key = match change {
            Change::OtherRecord
            | Change::MalformedRecord
            | Change::SheetContent
            | Change::UnlistedSubstream => observed as u16,
            _ => 0,
        };
        match self.records.entry((change, key)) {
            Entry::Occupied(mut entry) => {
                entry.get_mut().count = entry.get().count.saturating_add(count);
            },
            Entry::Vacant(entry) if self.error.is_none() => {
                // Reserve both the map node and the final report entry.
                if let Err(error) = budget.charge(2 * size_of::<Record>() + 64) {
                    self.error = Some(error);
                    return;
                }
                entry.insert(Record {
                    change,
                    description: "",
                    offset,
                    observed,
                    record_type: None,
                    count,
                });
            },
            _ => {},
        }
    }

    fn finish(mut self, version: BiffVersion) -> Result<Report> {
        if let Some(error) = self.error {
            return Err(error.into());
        }
        for mut record in self.records.into_values() {
            let defect = if version == BiffVersion::Biff4 {
                record.change.biff4().map(crate::Defect::Biff4)
            } else {
                record.change.biff5().map(crate::Defect::Biff5)
            };
            record.description = match record.change {
                Change::FormulaText => {
                    "the formula could not be translated and its stored result was retained"
                },
                Change::FormulaName => {
                    "the formula uses a legacy name index and retains its stored result"
                },
                Change::FormulaExternal => {
                    "the formula references an external or omitted sheet and retains its stored result"
                },
                Change::MacroFormula => {
                    "a macro-sheet operation was omitted and its stored result retained"
                },
                Change::SharedFormula => {
                    "a member of the shared formula group retained only its stored result"
                },
                Change::Picture => "a picture or its image data was omitted",
                Change::OleObject => "a worksheet OLE object or link was omitted",
                Change::Control => "a worksheet form control was omitted",
                Change::ObjectMacro => "a macro assigned to a drawing object was omitted",
                Change::MacroSheet => {
                    "the macro sheet or module was replaced by an empty worksheet"
                },
                Change::ChartSheet => {
                    "the chart was dropped and its tab retained as an empty worksheet"
                },
                Change::WindowSettings => {
                    "workbook window geometry or display options were normalized"
                },
                Change::UsedAttributeFlags => {
                    "cell formatting uses explicit values where the source inherits from a style"
                },
                _ => defect
                    .ok_or(Error::InvalidData(
                        "unrecognized change in the legacy BIFF grammar",
                    ))?
                    .description(),
            };
            record.record_type = match record.change {
                Change::OtherRecord | Change::MalformedRecord => Some(record.observed as u16),
                Change::SharedFormula => Some(0x04bc),
                Change::WindowSettings => Some(0x003d),
                Change::OleObject | Change::Control | Change::ObjectMacro => Some(0x005d),
                Change::UsedAttributeFlags => Some(if version == BiffVersion::Biff4 {
                    0x0443
                } else {
                    0x00e0
                }),
                _ => defect.and_then(|d| d.record_type()),
            };
            self.report.records.push(record);
        }
        litchi_core::sort::by_key(&mut self.report.records, |r| r.offset);
        Ok(self.report)
    }
}

pub(crate) fn unsupported_source() -> Error {
    crate::Error::UnsupportedFeature(
        "a BIFF8 upgrade requires an Excel 4.0 worksheet or Excel 5.0/95 workbook".to_owned(),
    )
    .into()
}

/// Upgrades an Excel 4.0 worksheet or Excel 5.0/95 workbook in memory. Ordinary
/// saves of the source remain byte-preserving. Unsupported formulas retain their cached values.
///
/// # Errors
///
/// Returns a typed error for encryption, other BIFF versions, invalid framing,
/// exceeded source limits or an output the BIFF8 reader cannot reopen.
pub fn to_biff8(source: &[u8], options: OpenOptions<'_>) -> Result<Upgraded> {
    let limits = options.source_limits_value();
    if source.len() > limits.max_input_bytes() {
        return Err(crate::Error::Limit {
            kind: crate::error::LimitKind::InputBytes,
            observed: source.len() as u64,
            maximum: limits.max_input_bytes() as u64,
        }
        .into());
    }
    let mut budget = Budget::new(limits.max_aggregate_bytes());
    let mut properties = Vec::new();
    let mut omitted = Vec::new();
    let (mut book, mut reading) = match legacy::classify_bare_stream(source) {
        Some(legacy::BareStream::Excel4Worksheet) => {
            let mut reading = Reading::for_upgrade(BiffVersion::Biff4, budget);
            (
                legacy::sheet::read_single_worksheet(&mut reading, source)?,
                reading,
            )
        },
        Some(legacy::BareStream::Unsupported(version)) => {
            return Err(crate::Error::UnsupportedBiffVersion(version as u16).into());
        },
        None => {
            let mut ole = litchi_cfb::OleFile::open(
                Cursor::new(source),
                litchi_cfb::OleFileLimits::new(limits.max_input_bytes() as u64)?,
            )?;
            crate::raw::preflight_ole_file(&ole, limits)?;
            let stream =
                crate::package::biff5_book_stream(&mut ole)?.ok_or_else(unsupported_source)?;
            let book_name = if ole.exists(&["Workbook"]) {
                "Workbook"
            } else {
                "Book"
            };
            ole.visit_directory_entry_refs(&[], usize::MAX, |entry| -> Result<()> {
                if !entry.name.eq_ignore_ascii_case(book_name)
                    && !crate::package::PROPERTY_SET_STREAMS
                        .iter()
                        .any(|name| entry.name.eq_ignore_ascii_case(name))
                {
                    budget.charge(size_of::<String>() + entry.name.len())?;
                    omitted.push(entry.name.clone());
                }
                Ok(())
            })?;
            for name in crate::package::PROPERTY_SET_STREAMS {
                if ole.exists(&[name]) {
                    budget.charge(ole.stream_len(&[name])? as usize)?;
                    properties.push((name, ole.open_stream(&[name])?));
                }
            }
            let mut reading = Reading::for_upgrade(BiffVersion::Biff5, budget);
            (
                legacy::sheet::read_workbook(&mut reading, &stream)?,
                reading,
            )
        },
    };
    if book.sheets.is_empty() {
        return Err(crate::Error::UnsupportedFeature(
            "the legacy workbook has no worksheet to upgrade".into(),
        )
        .into());
    }
    let mut report = reading
        .audit
        .take()
        .ok_or(Error::InvalidData("missing legacy upgrade report"))?
        .finish(reading.version)?;
    report.omitted_entries = omitted;
    prepare_book(&mut book, &mut report, &mut reading.budget)?;
    let written = book::write_with_property_streams(&book, options, Some(properties))
        .map_err(crate::package::legacy_write_error)?;
    reading
        .budget
        .charge(written.package.reader_ref()?.get_ref().get_ref().len())?;
    report.formulas = written.summary.formulas;
    report.writer_findings = written.findings;
    Ok(Upgraded {
        package: written.package,
        report,
    })
}

fn prepare_book(book: &mut Book, report: &mut Report, budget: &mut Budget) -> Result<()> {
    let protection = &book.protection;
    report.protected_objects =
        u64::from(protection.structure || protection.windows || protection.password_hash.is_some());
    for (index, sheet) in book.sheets.iter_mut().enumerate() {
        report.text_cells += sheet
            .cells
            .iter()
            .filter(|c| matches!(c.value, Value::Text(_)))
            .count() as u64;
        if sheet.protection.protected {
            report.protected_objects += 1;
        } else if sheet.protection.objects
            || sheet.protection.scenarios
            || sheet.protection.password_hash.is_some()
        {
            legacy::reserve_one(
                budget,
                &mut report.inactive_protection,
                "reporting inactive worksheet protection",
            )?;
            report.inactive_protection.push(index);
        }
        for note in &mut sheet.notes {
            // BIFF8 requires a nonempty author. Use the same neutral token as XLSX-to-XLS.
            note.author.push(' ');
            legacy::reserve_one(
                budget,
                &mut report.normalized_notes,
                "reporting legacy notes",
            )?;
            report.normalized_notes.push(book::Location::Cell {
                sheet: index,
                row: note.row,
                column: note.column,
            });
        }
    }
    Ok(())
}
