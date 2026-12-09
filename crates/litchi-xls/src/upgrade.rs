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
    /// Formula cells keep their cached results; the formulas are not read.
    FormulaText,
    /// A formula referred to a legacy defined-name or external-name index.
    FormulaName,
    /// A formula referred to an external workbook or an omitted worksheet.
    FormulaExternal,
    /// A shared formula definition was replaced by individual formulas or cached values.
    SharedFormula,
    /// A formula announced a text result whose `STRING` record does not follow; the cell reads as empty text.
    MissingStringResult,
    /// A `NUMBER`, `RK`, `MULRK` or `FORMULA` value is not a finite number (an infinity or a NaN).
    NonFiniteNumber,
    /// A `NUMBER`, `RK`, `MULRK` or `FORMULA` value is a subnormal number or negative zero, which Excel 97 and later do not store; it reads as zero.
    SubnormalOrNegativeZero,
    /// Defined names (`NAME` records) are not read.
    DefinedNames,
    /// Embedded charts (nested `BOF`..`EOF` substreams) are not read.
    EmbeddedChart,
    /// Drawing objects (`OBJ`, `TXO`, `IMDATA` and related records) are not read.
    DrawingObjects,
    /// The character formatting runs of rich text (`RSTRING`) are not read; the text is.
    RichTextRuns,
    /// Text not valid in the file's code page was decoded with U+FFFD replacement characters.
    TextDecoding,
    /// The `CODEPAGE` record names a code page without a decoder; text is decoded as Windows-1252.
    CodePage,
    /// The selection of a window pane other than the active one is not read.
    CellSelection,
    /// A `SELECTION` record's active cell lies outside its active range; both are kept.
    ActiveCell,
    /// `WINDOW2` or `WSBOOL` flags the workbook model does not hold (outline symbols, a custom gridline colour, frozen panes without a split, the `WINDOW2` bit 0x0800 these formats do not define, automatic page breaks, applied outline styles) are not read.
    ViewFlags,
    /// `SETUP` fields the workbook model does not hold are not read.
    PageSetupFields,
    /// A `SETUP` paper size is a printer-driver identifier (118..=255); it is kept as stored.
    PaperSize,
    /// A `FONT` family is outside 0..=5; it reads from its low nibble (no family when that is outside 1..=5 too), as the Excel 97-2003 reader and LibreOffice read it.
    FontFamily,
    /// A `FONT` record has an empty name; a renderer substitutes its default face.
    FontName,
    /// An `XF` names font 4, which does not exist, or a font past the font table; it uses the default font.
    FontReference,
    /// An `XF` names a number format that is neither built in nor defined; it uses General.
    NumberFormatReference,
    /// A cell, `ROW` or `COLINFO` record names an `XF` past the XF table; it uses the default cell format.
    XfReference,
    /// A record this reader does not interpret is not read.
    OtherRecord,
    /// A cell record named a position a later record also names; the later record wins, as in Excel.
    DuplicateCell,
    /// A record this reader interprets was malformed and is skipped.
    MalformedRecord,
    /// Bytes other than zero padding follow the last substream's `EOF` record; they are not read.
    TrailingData,
    /// Content beyond a limit of the workbook model (fonts, cell formats, number formats, text length) was shortened or left out, once per decision.
    Biff8Limit,
    /// A cell `XF`'s used-attribute flags say an attribute comes from its parent style, and that attribute differs from the parent's: the cell XF's own attribute is read instead.
    UsedAttributeFlags,
    /// A `FORMAT` record's identifier is one a workbook does not define (a built-in identifier other than 5-8 and 41-44, or one past 0x01FF), or repeats an earlier one; the later record is kept.
    FormatIdentifier,
    /// A chart sheet, macro sheet, dialog sheet or Visual Basic module is not read and not listed among the sheets.
    SheetContent,
    /// A `BOUNDSHEET` position does not lead to a worksheet, which is not read.
    SheetPosition,
    /// A substream after the workbook globals that no `BOUNDSHEET` entry leads to is not read.
    UnlistedSubstream,
    /// A sheet name later Excel versions do not accept (a character of `: \ * ? / [ ]`, an edge apostrophe, an empty or a repeated name) was repaired: each such character became `_`, edge apostrophes were dropped, an empty name became `Sheet` and a repeated one gained a ` (n)` suffix.
    SheetName,
    /// Every worksheet that is read is hidden, because the visible ones are not read; a workbook shows at least one sheet, so the first is shown.
    NoVisibleSheet,
    /// The `WINDOW1` active tab or first visible tab names a hidden worksheet; it moves to the first visible one, as LibreOffice moves it.
    HiddenTab,
    /// The Visual Basic project stored beside the workbook is not read.
    VbaProject,
}

/// Occurrences of one translation decision. Unhandled record types and omitted
/// sheet types have separate entries. Offsets refer to the original BIFF stream.
#[derive(Debug, Clone, PartialEq, Eq)]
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
pub struct Report {
    /// Source record decisions, grouped by kind.
    pub records: Vec<Record>,
    /// Omitted top-level compound-file streams and storages, by original name.
    pub omitted_entries: Vec<String>,
    /// Decisions made by the BIFF8 writer, including cell and style limits.
    pub writer_findings: Vec<book::Finding>,
    /// Text cell values translated from the source code page to the BIFF8 shared string table.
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
        self.report.records = self.records.into_values().map(|mut record| {
            let defect = if version == BiffVersion::Biff4 {
                record.change.biff4().map(crate::Defect::Biff4)
            } else {
                record.change.biff5().map(crate::Defect::Biff5)
            }.expect("change belongs to the source BIFF grammar");
            record.description = match record.change {
                Change::FormulaText => "the formula could not be translated and its stored result was retained",
                Change::FormulaName => "the formula uses a legacy name index and retains its stored result",
                Change::FormulaExternal => "the formula references an external or omitted sheet and retains its stored result",
                Change::SharedFormula => "the shared formula group was replaced by individual formulas or stored results",
                _ => defect.description(),
            };
            record.record_type = match record.change {
                Change::OtherRecord | Change::MalformedRecord => Some(record.observed as u16),
                Change::SharedFormula => Some(0x04bc),
                _ => defect.record_type(),
            };
            record
        }).collect();
        self.report.records.sort_by_key(|r| r.offset);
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
        .expect("upgrade reader has an audit")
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
