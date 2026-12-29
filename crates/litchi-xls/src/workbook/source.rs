//! Read-only source-backed access to existing BIFF8 XLS workbooks.
//!
//! Opening this owner validates the CFB directory, workbook globals, and
//! worksheet offset topology without materializing worksheet payload. A
//! selected cell query incrementally reads and parses only the selected
//! worksheet through its valid EOF. Convenience queries run sequentially;
//! callers that need cooperative cancellation can use the explicit
//! `*_with_execution` variants. Finite scan limits remain mandatory for
//! bounded work.

use super::query_cache::{CellSlot, IndexCandidate, QueryIndexCache, WorksheetCellIndex};
use crate::cell::{Cell, value_from_record};
use crate::error::Error;
use crate::leniency::{EncodingDefect, Leniency, ToleranceLog, ToleranceReport};
use crate::number_format::{DateSystem, Formatting};
use crate::records::{
    BofRecord, BoundSheetRecord, CellRecord, DimensionsRecord, Encoding, FormulaValue,
    MeasuredCell, SharedStringEntryLocation, SharedStringScanError, SharedStringSstScan,
    SharedStringSstSegment, SheetType, decode_shared_string_entry, scan_shared_string_records,
};
use crate::{SheetKind, SheetVisibility, raw::Reader};
use litchi_biff::{Limits as BiffLimits, RecordRef, Records as BiffRecords};
use litchi_cfb::{
    ArtifactFingerprint, OleError, SharedOleFile, SharedOleFileLimits, SharedOleStreamCursor,
    StreamChainHint, ValidatedOverlayPlan,
};
#[cfg(any(unix, windows))]
use litchi_core::FileSource;
use litchi_core::sheet::Cell as CellTrait;
use litchi_core::{
    ExecutionContext, ExecutionError, ReadAt, SequentialTextWriter, SheetTextLayout, SourceVersion,
    TextObjectKind, TextOutputError, TextOutputOptions, TextOutputReport,
};
use std::collections::HashMap;
use std::fmt;
use std::io::{self, Cursor, Write};
use std::path::Path;
use std::sync::{Arc, Mutex, OnceLock};

const BOF: u16 = 0x0809;
const EOF: u16 = 0x000A;
const CODEPAGE: u16 = 0x0042;
const BOUND_SHEET: u16 = 0x0085;
const FILEPASS: u16 = 0x002F;
const SST: u16 = 0x00FC;
const CONTINUE: u16 = 0x003C;
const STRING: u16 = 0x0207;
const BIFF8: u16 = 0x0600;
const WORKBOOK_BOF_TYPE: u16 = 0x0005;
const WORKSHEET_BOF_TYPE: u16 = 0x0010;
const DEFAULT_CODEPAGE: u16 = 1252;
const DEFAULT_GLOBAL_BYTES: u64 = 128 * 1024 * 1024;
const DEFAULT_GLOBAL_RECORDS: usize = 1_000_000;
const DEFAULT_SST_ENTRIES: usize = 1_000_000;
const DEFAULT_WORKSHEET_BYTES: u64 = 128 * 1024 * 1024;
const DEFAULT_WORKSHEET_RECORDS: usize = 1_000_000;
const DEFAULT_TEXT_CELLS: usize = 1_000_000;
const DEFAULT_TEXT_BYTES: u64 = 128 * 1024 * 1024;
const DEFAULT_SHEET_COUNT: usize = 4_096;
const DEFAULT_MATERIALIZE_BYTES: u64 = 128 * 1024 * 1024;
const DEFAULT_QUERY_INDEX_BYTES: u64 = 2 * 1024 * 1024;
const MATERIALIZE_CHUNK_BYTES: usize = 64 * 1024;
/// Workbook globals records whose bytes are fetched exactly rather than in a
/// window: one read for the header, one for the payload and the next record's
/// header.
///
/// [MS-XLS] 2.1.7.20.1 gives the globals substream as
/// `GLOBALS = BOF [WriteProtect] [FilePass] [Template] ...`, so a `FilePass`
/// record is one of the first three. Four records cover that prefix, and the
/// last one's fetch also buffers the fifth record's header.
const GLOBALS_EXACT_PROLOGUE_RECORDS: usize = 4;
/// First window fill after the exact prologue; one CFB sector.
const GLOBALS_FIRST_WINDOW_BYTES: u64 = 512;
/// Upper bound the window fill size doubles to.
const GLOBALS_MAX_WINDOW_BYTES: u64 = 64 * 1024;
/// First window fill of a worksheet scan; one CFB sector.
const WORKSHEET_FIRST_WINDOW_BYTES: u64 = 512;
/// Upper bound the worksheet window fill size doubles to.
const WORKSHEET_MAX_WINDOW_BYTES: u64 = 64 * 1024;
/// Mean framed bytes per record at or below which a worksheet scan fills in
/// windows; above it each fill covers only the bytes the current record needs.
const WORKSHEET_DENSE_FRAME_BYTES: u64 = 1024;

/// Limits for one source-backed XLS owner.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct SourceBackedLimits {
    /// Maximum physical CFB input size.
    pub max_input_bytes: u64,
    /// Maximum bytes copied by an eager materialization fallback.
    pub max_materialize_bytes: u64,
    /// Maximum bytes retained while parsing workbook globals.
    pub max_global_bytes: u64,
    /// Maximum BIFF records in workbook globals.
    pub max_global_records: usize,
    /// Maximum unique or total SST entries accepted.
    pub max_sst_entries: usize,
    /// Maximum logical bytes traversed for one worksheet query.
    pub max_worksheet_scan_bytes: u64,
    /// Maximum BIFF records parsed for one worksheet query.
    pub max_worksheet_scan_records: usize,
    /// Maximum unique cells retained while projecting one worksheet to text.
    pub max_text_cells: usize,
    /// Maximum owned string/error bytes retained while projecting one worksheet.
    pub max_text_bytes: u64,
    /// Maximum number of `BoundSheet8` entries.
    pub max_sheet_count: usize,
    /// Maximum logical bytes retained by selected-query worksheet indexes.
    /// Zero disables the optional query index cache.
    pub max_query_index_bytes: u64,
}

impl Default for SourceBackedLimits {
    fn default() -> Self {
        Self::DEFAULT
    }
}

impl SourceBackedLimits {
    /// The default finite limits.
    pub const DEFAULT: Self = Self {
        max_input_bytes: SharedOleFileLimits::MAX_INPUT_BYTES,
        max_materialize_bytes: DEFAULT_MATERIALIZE_BYTES,
        max_global_bytes: DEFAULT_GLOBAL_BYTES,
        max_global_records: DEFAULT_GLOBAL_RECORDS,
        max_sst_entries: DEFAULT_SST_ENTRIES,
        max_worksheet_scan_bytes: DEFAULT_WORKSHEET_BYTES,
        max_worksheet_scan_records: DEFAULT_WORKSHEET_RECORDS,
        max_text_cells: DEFAULT_TEXT_CELLS,
        max_text_bytes: DEFAULT_TEXT_BYTES,
        max_sheet_count: DEFAULT_SHEET_COUNT,
        max_query_index_bytes: DEFAULT_QUERY_INDEX_BYTES,
    };

    /// Creates defaults with an explicit CFB input ceiling.
    pub fn new(max_input_bytes: u64) -> std::result::Result<Self, SourceBackedError> {
        let limits = Self {
            max_input_bytes,
            ..Self::default()
        };
        limits.validate()?;
        Ok(limits)
    }

    /// Sets the CFB input ceiling.
    #[must_use]
    pub const fn with_max_input_bytes(mut self, value: u64) -> Self {
        self.max_input_bytes = value;
        self
    }

    /// Sets the eager-materialization byte ceiling.
    #[must_use]
    pub const fn with_max_materialize_bytes(mut self, value: u64) -> Self {
        self.max_materialize_bytes = value;
        self
    }

    /// Sets the workbook-global byte ceiling.
    #[must_use]
    pub const fn with_max_global_bytes(mut self, value: u64) -> Self {
        self.max_global_bytes = value;
        self
    }

    /// Sets the workbook-global record ceiling.
    #[must_use]
    pub const fn with_max_global_records(mut self, value: usize) -> Self {
        self.max_global_records = value;
        self
    }

    /// Sets the shared-string entry ceiling.
    #[must_use]
    pub const fn with_max_sst_entries(mut self, value: usize) -> Self {
        self.max_sst_entries = value;
        self
    }

    /// Sets the selected worksheet byte ceiling.
    #[must_use]
    pub const fn with_max_worksheet_scan_bytes(mut self, value: u64) -> Self {
        self.max_worksheet_scan_bytes = value;
        self
    }

    /// Sets the selected worksheet record ceiling.
    #[must_use]
    pub const fn with_max_worksheet_scan_records(mut self, value: usize) -> Self {
        self.max_worksheet_scan_records = value;
        self
    }

    /// Sets the maximum unique cells retained for one source-backed text projection.
    #[must_use]
    pub const fn with_max_text_cells(mut self, value: usize) -> Self {
        self.max_text_cells = value;
        self
    }

    /// Sets the maximum owned string/error bytes retained for one source-backed text projection.
    #[must_use]
    pub const fn with_max_text_bytes(mut self, value: u64) -> Self {
        self.max_text_bytes = value;
        self
    }

    /// Sets the `BoundSheet8` count ceiling.
    #[must_use]
    pub const fn with_max_sheet_count(mut self, value: usize) -> Self {
        self.max_sheet_count = value;
        self
    }

    /// Sets the logical byte ceiling for retained selected-query indexes.
    /// Passing zero disables the optional cache without changing query
    /// correctness or the ordinary worksheet scan limits.
    #[must_use]
    pub const fn with_max_query_index_bytes(mut self, value: u64) -> Self {
        self.max_query_index_bytes = value;
        self
    }

    fn validate(self) -> std::result::Result<Self, SourceBackedError> {
        if self.max_global_bytes == 0
            || self.max_materialize_bytes == 0
            || self.max_global_records == 0
            || self.max_sst_entries == 0
            || self.max_worksheet_scan_bytes == 0
            || self.max_worksheet_scan_records == 0
            || self.max_text_cells == 0
            || self.max_text_bytes == 0
            || self.max_sheet_count == 0
        {
            return Err(SourceBackedError::ResourceLimit {
                resource: "source-backed XLS limit",
                observed: 0,
                maximum: 1,
            });
        }
        SharedOleFileLimits::new(self.max_input_bytes).map_err(SourceBackedError::Cfb)?;
        Ok(self)
    }
}

/// Options for opening a source-backed XLS owner.
///
/// Mirrors [`crate::OpenOptions`] for the source-backed open: the finite scan
/// limits every query runs under plus the policy for non-structural
/// formatting defects. The Excel-compatible repairs
/// ([`crate::CellFormatDefect`], [`crate::EncodingDefect`], ...) are applied
/// and recorded under every leniency variant; the
/// [`crate::FormattingDefect`] and [`crate::SheetNameDefect`] classes are
/// repaired only under the [`Leniency`] variant that enables them.
/// Everything repaired is enumerable through
/// [`SourceBackedWorkbook::tolerance_report`].
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct SourceBackedOptions {
    limits: SourceBackedLimits,
    leniency: Leniency,
    external_link_limits: crate::ExternalLinkLimits,
}

impl SourceBackedOptions {
    /// Creates default options: default finite limits, [`Leniency::Strict`].
    #[must_use]
    pub const fn new() -> Self {
        Self {
            limits: SourceBackedLimits::DEFAULT,
            leniency: Leniency::Strict,
            external_link_limits: crate::ExternalLinkLimits::new(),
        }
    }

    /// Current finite scan limits.
    #[must_use]
    pub const fn limits_value(&self) -> SourceBackedLimits {
        self.limits
    }

    /// Sets the finite scan limits.
    #[must_use]
    pub const fn limits(mut self, limits: SourceBackedLimits) -> Self {
        self.limits = limits;
        self
    }

    /// Current formatting-defect policy.
    #[must_use]
    pub const fn leniency_value(&self) -> Leniency {
        self.leniency
    }

    /// Sets the formatting-defect policy.
    #[must_use]
    pub const fn leniency(mut self, leniency: Leniency) -> Self {
        self.leniency = leniency;
        self
    }

    /// The bounds on the external-link records of the workbook: the open
    /// refuses a workbook past one, and an eager materialization keeps the
    /// records within them.
    #[must_use]
    pub const fn external_link_limits_value(&self) -> crate::ExternalLinkLimits {
        self.external_link_limits
    }

    /// Sets the bounds on the external-link records of the workbook, which
    /// the open and an eager materialization apply.
    #[must_use]
    pub const fn external_link_limits(mut self, limits: crate::ExternalLinkLimits) -> Self {
        self.external_link_limits = limits;
        self
    }
}

impl Default for SourceBackedOptions {
    fn default() -> Self {
        Self::new()
    }
}

/// Errors specific to source-backed XLS access.
#[derive(Debug)]
pub enum SourceBackedError {
    /// An underlying positional-source error.
    Io(io::Error),
    /// A CFB validation or range-read error.
    Cfb(OleError),
    /// A shared property-set or object operation failed with typed
    /// refusal/conflict information.
    Object(litchi_ole_common::Error),
    /// An existing XLS semantic codec rejected the source.
    Parse(Error),
    /// The source changed between two consistency fences.
    SourceChanged {
        /// Version captured before the operation.
        expected: SourceVersion,
        /// Version observed after the operation.
        observed: SourceVersion,
    },
    /// A configured or observed resource exceeded its finite ceiling.
    ResourceLimit {
        /// Resource whose ceiling was crossed.
        resource: &'static str,
        /// Observed amount.
        observed: u64,
        /// Configured ceiling.
        maximum: u64,
    },
    /// A bounded materialization allocation could not be reserved.
    Allocation {
        /// Allocation being attempted.
        resource: &'static str,
        /// Requested bytes.
        requested: u64,
    },
    /// A `FILEPASS` record was found; this read-only owner does not decrypt.
    EncryptedUnsupported,
    /// The caller's cooperative execution context cancelled the operation.
    Execution(ExecutionError),
    /// No `Workbook` or `Book` stream exists.
    WorkbookStreamMissing,
    /// The source is a valid legacy BIFF workbook whose version is not BIFF8.
    UnsupportedBiffVersion(u16),
    /// A requested worksheet does not exist.
    WorksheetNotFound(String),
    /// The workbook violates source-owner structural requirements.
    InvalidData(String),
}

impl fmt::Display for SourceBackedError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::Io(error) => write!(formatter, "source I/O error: {error}"),
            Self::Cfb(error) => write!(formatter, "source CFB error: {error}"),
            Self::Object(error) => write!(formatter, "source XLS object error: {error}"),
            Self::Parse(error) => write!(formatter, "source XLS parse error: {error}"),
            Self::SourceChanged { expected, observed } => write!(
                formatter,
                "source changed from {expected:?} to {observed:?}"
            ),
            Self::ResourceLimit {
                resource,
                observed,
                maximum,
            } => write!(
                formatter,
                "source-backed XLS {resource} limit exceeded: observed {observed}, maximum {maximum}"
            ),
            Self::Allocation {
                resource,
                requested,
            } => write!(
                formatter,
                "source-backed XLS {resource} allocation failed for {requested} bytes"
            ),
            Self::EncryptedUnsupported => {
                formatter.write_str("encrypted XLS FILEPASS is unsupported by source-backed reads")
            },
            Self::Execution(error) => {
                write!(formatter, "source-backed XLS execution error: {error}")
            },
            Self::WorkbookStreamMissing => {
                formatter.write_str("XLS Workbook/Book stream is missing")
            },
            Self::UnsupportedBiffVersion(version) => {
                write!(
                    formatter,
                    "unsupported legacy BIFF version: 0x{version:04X}"
                )
            },
            Self::WorksheetNotFound(name) => write!(formatter, "worksheet not found: {name}"),
            Self::InvalidData(message) => formatter.write_str(message),
        }
    }
}

impl std::error::Error for SourceBackedError {
    fn source(&self) -> Option<&(dyn std::error::Error + 'static)> {
        match self {
            Self::Io(error) => Some(error),
            Self::Cfb(error) => Some(error),
            Self::Object(error) => Some(error),
            Self::Parse(error) => Some(error),
            Self::Execution(error) => Some(error),
            Self::SourceChanged { .. }
            | Self::ResourceLimit { .. }
            | Self::Allocation { .. }
            | Self::EncryptedUnsupported
            | Self::WorkbookStreamMissing
            | Self::UnsupportedBiffVersion(_)
            | Self::WorksheetNotFound(_)
            | Self::InvalidData(_) => None,
        }
    }
}

impl From<io::Error> for SourceBackedError {
    fn from(error: io::Error) -> Self {
        Self::Io(error)
    }
}

impl From<OleError> for SourceBackedError {
    fn from(error: OleError) -> Self {
        match error {
            OleError::SourceChanged { expected, observed } => {
                Self::SourceChanged { expected, observed }
            },
            OleError::LimitExceeded {
                resource,
                observed,
                maximum,
            } => Self::ResourceLimit {
                resource,
                observed,
                maximum,
            },
            other => Self::Cfb(other),
        }
    }
}

impl From<litchi_ole_common::Error> for SourceBackedError {
    fn from(error: litchi_ole_common::Error) -> Self {
        Self::Object(error)
    }
}

impl From<Error> for SourceBackedError {
    fn from(error: Error) -> Self {
        Self::Parse(error)
    }
}

impl From<ExecutionError> for SourceBackedError {
    fn from(error: ExecutionError) -> Self {
        Self::Execution(error)
    }
}

type Result<T> = std::result::Result<T, SourceBackedError>;

#[derive(Debug, Clone)]
struct SheetEntry {
    workbook_index: usize,
    worksheet_index: Option<usize>,
    name: String,
    visibility: SheetVisibility,
    kind: SheetKind,
    start: u64,
    end: u64,
    /// The span of merge, hyperlink and tooltip records.
    /// Unset means unscanned. A cached None means the sheet has none of these records.
    link_span: OnceLock<Option<(u64, u64)>>,
    has_tables: OnceLock<bool>,
}

/// The dynamic source identity retained when a deferred target is handed to
/// another owner (for example `Package::from_source`). The target's composed
/// source reports a source mutation as I/O, so the handoff keeps the original
/// positional source and CFB view for typed freshness checks.
struct SourceFence {
    source: Arc<dyn ReadAt>,
    cfb: Arc<SharedOleFile>,
    expected_version: SourceVersion,
}

struct SourceInner {
    source: Arc<dyn ReadAt>,
    cfb: Arc<SharedOleFile>,
    expected_version: SourceVersion,
    source_fence: Option<Arc<SourceFence>>,
    workbook_path: Arc<[String]>,
    workbook_stream_len: u64,
    // Share the verified link bounds with the same immutable snapshot as
    // the query index, including when it is handed off with a source fence.
    sheets: Arc<[SheetEntry]>,
    worksheet_names: Box<[String]>,
    sst: Arc<SharedStringSstScan>,
    formatting: Arc<Formatting>,
    settings: settings::Globals,
    styles: Option<Arc<StyleTables>>,
    encoding: Encoding,
    limits: SourceBackedLimits,
    leniency: Leniency,
    external_link_limits: crate::ExternalLinkLimits,
    query_cache: Arc<QueryIndexCache>,
    /// Repairs applied so far: the globals repairs the open made, plus the
    /// cell-XF repairs lazy worksheet scans record as queries run.
    tolerance: Mutex<ToleranceReport>,
    /// Per sheet, what the cell cursor's validating scan found, kept so a
    /// later cursor over the same immutable snapshot skips it.
    cursor_checks: Box<[OnceLock<cursor::Check>]>,
    /// The checked overlay plan a committed source-backed family edit
    /// (`crate::source_backed`) writes. A committed owner keeps its original
    /// parsed globals until a read needs the composed source.
    pending: Option<Arc<ValidatedOverlayPlan>>,
    /// Lazily opened target owner for a pending same-length overlay. The
    /// source-backed commit has already validated the composed worksheet; the
    /// complete target owner is therefore a read-time cache, not part of the
    /// commit-time allocation path.
    materialized: OnceLock<Arc<SourceInner>>,
    /// Whether this owner is the shallow deferred cell publication wrapper.
    deferred: bool,
}

impl SourceInner {
    /// Record the Excel-compatible repair for a cell `ixfe` that cannot
    /// format a cell, if it cannot. The lock is taken only on the defect
    /// path, so a conforming sheet scan never synchronizes.
    fn check_cell_xf(&self, formatting: &Formatting, index: u16, row: u16) {
        if !formatting.cell_xf_needs_repair(index) {
            return;
        }
        let mut report = self
            .tolerance
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner());
        formatting.check_cell_xf(index, u32::from(row), &mut report);
    }

    /// Record the Excel-compatible lossy decode of a `Label` record whose
    /// text holds an unpaired UTF-16 surrogate, if it does. Like
    /// [`Self::check_cell_xf`], the lock is taken only on the defect path.
    fn check_label_text(&self, kind: u16, payload: &[u8]) {
        let Some((row, col, _unit)) = CellRecord::label_unpaired_surrogate(kind, payload) else {
            return;
        };
        self.tolerance
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner())
            .record(
                EncodingDefect::LabelSurrogate,
                u32::from(row),
                u32::from(col),
            );
    }
}

/// An immutable, cheaply cloned source-backed XLS workbook.
#[derive(Clone)]
pub struct SourceBackedWorkbook {
    inner: Arc<SourceInner>,
}

impl fmt::Debug for SourceBackedWorkbook {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("SourceBackedWorkbook")
            .field("worksheet_count", &self.inner.worksheet_names.len())
            .field("sheet_count", &self.inner.sheets.len())
            .field("workbook_stream_len", &self.inner.workbook_stream_len)
            .finish_non_exhaustive()
    }
}

/// A lifetime-free source-backed worksheet handle.
#[derive(Clone)]
pub struct SourceBackedWorksheet {
    owner: Arc<SourceInner>,
    sheet_index: usize,
}

impl fmt::Debug for SourceBackedWorksheet {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("SourceBackedWorksheet")
            .field("name", &self.owner.sheets[self.sheet_index].name)
            .field(
                "index",
                &self.owner.sheets[self.sheet_index]
                    .worksheet_index
                    .unwrap_or_default(),
            )
            .finish()
    }
}

/// Owned metadata for one worksheet, without source offsets or CFB IDs.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct SourceBackedWorksheetDescriptor {
    index: usize,
    workbook_index: usize,
    name: String,
    visibility: SheetVisibility,
    kind: SheetKind,
}

impl SourceBackedWorksheetDescriptor {
    /// Zero-based worksheet index used by source-backed lookup.
    #[must_use]
    pub const fn index(&self) -> usize {
        self.index
    }

    /// Zero-based workbook-tab index.
    #[must_use]
    pub const fn workbook_index(&self) -> usize {
        self.workbook_index
    }

    /// Worksheet name.
    #[must_use]
    pub fn name(&self) -> &str {
        &self.name
    }

    /// Sheet visibility.
    #[must_use]
    pub const fn visibility(&self) -> SheetVisibility {
        self.visibility
    }

    /// Sheet kind.
    #[must_use]
    pub const fn kind(&self) -> SheetKind {
        self.kind
    }

    /// Whether the worksheet tab is visible.
    #[must_use]
    pub const fn is_visible(&self) -> bool {
        matches!(self.visibility, SheetVisibility::Visible)
    }
}

/// An owned result of one selected-cell lookup.
#[derive(Debug, Clone, PartialEq)]
pub struct SourceBackedCell {
    // SST counts are non-negative signed 32-bit integers. The sentinel
    // fits in the padding beside the XF and formula flag.
    sst: u32,
    formula: bool,
    formula_text: Option<crate::formula::Rendered>,
    xf: u16,
    row: u32,
    column: u32,
    value: litchi_core::sheet::CellValue,
}

impl SourceBackedCell {
    /// The shared string slot for a LabelSst value, if present.
    #[must_use]
    pub fn shared_string_index(&self) -> Option<u32> {
        (self.sst != u32::MAX).then_some(self.sst)
    }

    /// Whether this stored cell is a formula with a cached result.
    #[must_use]
    pub const fn is_formula(&self) -> bool {
        self.formula
    }

    /// The record's `ixfe` cell format index; resolve it with
    /// [`crate::Formatting::resolved_cell_format`].
    #[must_use]
    pub const fn xf_index(&self) -> u16 {
        self.xf
    }

    /// Formula text rendered from the cell's BIFF tokens, with its leading
    /// `=`.
    ///
    /// The positional owner renders without the workbook's name and
    /// external-sheet tables, so a formula that needs them (a 3-D or named
    /// reference) returns `None` here although [`Self::is_formula`] is true;
    /// the eager reader's `Cell::formula` renders those with the full
    /// workbook context.
    #[must_use]
    pub fn formula(&self) -> Option<&str> {
        self.formula_text.as_ref().map(|f| f.native().as_ref())
    }

    /// Whether the stored tokens describe a standalone worksheet formula
    /// that can be replayed without consulting the workbook tables.
    #[must_use]
    pub fn is_standalone_formula(&self) -> bool {
        self.formula_text.as_ref().is_some_and(|r| r.local)
    }

    /// Formula with native literal spelling and written grouping, without the leading equals sign.
    #[must_use]
    pub fn display_formula(&self) -> Option<&str> {
        self.formula_text
            .as_ref()
            .map(crate::formula::Rendered::display)
    }

    /// [`display_formula`](Self::display_formula) as shared text.
    #[must_use]
    pub fn display_formula_arc(&self) -> Option<Arc<str>> {
        self.formula_text
            .as_ref()
            .map(crate::formula::Rendered::display_arc)
    }

    /// Zero-based row.
    #[must_use]
    pub const fn row(&self) -> u32 {
        self.row
    }

    /// Zero-based column.
    #[must_use]
    pub const fn column(&self) -> u32 {
        self.column
    }

    /// Owned semantic cell value.
    #[must_use]
    pub const fn value(&self) -> &litchi_core::sheet::CellValue {
        &self.value
    }

    /// Consumes the lookup result and returns its value.
    #[must_use]
    pub fn into_value(self) -> litchi_core::sheet::CellValue {
        self.value
    }
}

struct SourceCheckedTextSink<'owner, 'output, W: ?Sized> {
    output: &'output mut W,
    owner: &'owner SourceInner,
    execution: Option<&'owner ExecutionContext>,
    failure: Arc<Mutex<Option<SourceBackedError>>>,
}

impl<'owner, 'output, W: ?Sized> SourceCheckedTextSink<'owner, 'output, W> {
    fn record_failure(&self, error: SourceBackedError) {
        let mut failure = self
            .failure
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner());
        if failure.is_none() {
            *failure = Some(error);
        }
    }

    fn check(&self) -> io::Result<()> {
        let result = self
            .execution
            .map_or(Ok(()), |context| {
                context.check().map_err(SourceBackedError::from)
            })
            .and_then(|()| self.owner.ensure_current());
        match result {
            Ok(()) => Ok(()),
            Err(error) => {
                let message = error.to_string();
                self.record_failure(error);
                Err(io::Error::other(message))
            },
        }
    }
}

impl<'owner, 'output, W: Write + ?Sized> Write for SourceCheckedTextSink<'owner, 'output, W> {
    fn write(&mut self, bytes: &[u8]) -> io::Result<usize> {
        self.check()?;
        let result = self.output.write(bytes);
        let _ = self.check();
        result
    }

    fn flush(&mut self) -> io::Result<()> {
        self.check()?;
        let result = self.output.flush();
        let _ = self.check();
        result
    }
}

fn take_source_text_failure(
    failure: &Arc<Mutex<Option<SourceBackedError>>>,
) -> Option<SourceBackedError> {
    failure
        .lock()
        .unwrap_or_else(|poisoned| poisoned.into_inner())
        .take()
}

#[derive(Default)]
struct FallibleTextCollector {
    bytes: Vec<u8>,
    allocation: Option<SourceBackedError>,
}

impl FallibleTextCollector {
    fn push_terminal_newline(&mut self, current_bytes: u64, max_output_bytes: u64) -> Result<()> {
        let required = current_bytes
            .checked_add(1)
            .ok_or(SourceBackedError::ResourceLimit {
                resource: "text output",
                observed: u64::MAX,
                maximum: max_output_bytes,
            })?;
        if required > max_output_bytes {
            return Err(SourceBackedError::ResourceLimit {
                resource: "text output",
                observed: required,
                maximum: max_output_bytes,
            });
        }
        self.bytes
            .try_reserve(1)
            .map_err(|_error| SourceBackedError::Allocation {
                resource: "source-backed text output",
                requested: 1,
            })?;
        self.bytes.push(b'\n');
        Ok(())
    }

    fn take_bytes(self) -> Vec<u8> {
        self.bytes
    }
}

impl Write for FallibleTextCollector {
    fn write(&mut self, bytes: &[u8]) -> io::Result<usize> {
        if let Err(_error) = self.bytes.try_reserve(bytes.len()) {
            let typed = SourceBackedError::Allocation {
                resource: "source-backed text output",
                requested: bytes.len() as u64,
            };
            let message = typed.to_string();
            self.allocation = Some(typed);
            return Err(io::Error::other(message));
        }
        self.bytes.extend_from_slice(bytes);
        Ok(bytes.len())
    }

    fn flush(&mut self) -> io::Result<()> {
        Ok(())
    }
}

struct SourceTextSheet {
    cells: HashMap<(u16, u16), litchi_core::sheet::CellValue>,
    max_row: u16,
    max_col: u16,
    charged_rows: u64,
    charged_columns: u64,
    retained_text_bytes: u64,
}

/// The cells one text projection charges against
/// [`TextOutputOptions::max_cells`]: the dense rectangles, and the stored
/// cells a sparse layout writes.
#[derive(Debug, Clone, Copy)]
struct TextCellBudget {
    used: u64,
    stored: u64,
    maximum: u64,
    layout: SheetTextLayout,
    /// Whether the dense rectangles charged so far exceed `maximum`, which
    /// makes an automatic layout sparse.
    dense_exceeded: bool,
}

impl TextCellBudget {
    const fn new(maximum: u64, layout: SheetTextLayout) -> Self {
        Self {
            used: 0,
            stored: 0,
            maximum,
            layout,
            dense_exceeded: false,
        }
    }

    /// Whether the workbook is written in the sparse layout, as far as the
    /// worksheets read so far decide.
    const fn sparse(&self) -> bool {
        match self.layout {
            SheetTextLayout::Dense => false,
            SheetTextLayout::Sparse => true,
            _ => self.dense_exceeded,
        }
    }

    /// Charge one newly stored cell; only a layout that may be sparse
    /// refuses here, because a dense layout already charged its rectangle.
    fn charge_stored(&mut self) -> Result<()> {
        self.stored = self.stored.saturating_add(1);
        if self.layout != SheetTextLayout::Dense && self.stored > self.maximum {
            return Err(SourceBackedError::ResourceLimit {
                resource: "sparse text cells",
                observed: self.stored,
                maximum: self.maximum,
            });
        }
        Ok(())
    }

    fn charge_additional(&mut self, cells: u64) -> Result<()> {
        if self.layout != SheetTextLayout::Dense {
            self.used = self.used.saturating_add(cells);
            self.dense_exceeded |= self.used > self.maximum;
            return Ok(());
        }
        let next = self
            .used
            .checked_add(cells)
            .ok_or(SourceBackedError::ResourceLimit {
                resource: "text cells",
                observed: u64::MAX,
                maximum: self.maximum,
            })?;
        if next > self.maximum {
            return Err(SourceBackedError::ResourceLimit {
                resource: "text cells",
                observed: next,
                maximum: self.maximum,
            });
        }
        self.used = next;
        Ok(())
    }
}

impl SourceTextSheet {
    fn new() -> Self {
        Self {
            cells: HashMap::new(),
            max_row: 0,
            max_col: 0,
            charged_rows: 0,
            charged_columns: 0,
            retained_text_bytes: 0,
        }
    }

    fn update_extent(
        &mut self,
        rows: u64,
        columns: u64,
        cell_budget: &mut TextCellBudget,
    ) -> Result<()> {
        let rows = rows.max(1);
        let columns = columns.max(1);
        let new_rows = self.charged_rows.max(rows);
        let new_columns = self.charged_columns.max(columns);
        let old_extent = self
            .charged_rows
            .checked_mul(self.charged_columns)
            .unwrap_or(u64::MAX);
        let new_extent = new_rows.checked_mul(new_columns).unwrap_or(u64::MAX);
        if new_extent > old_extent {
            cell_budget.charge_additional(new_extent - old_extent)?;
            self.charged_rows = new_rows;
            self.charged_columns = new_columns;
        }
        let max_row = u16::try_from(new_rows.saturating_sub(1)).unwrap_or(u16::MAX);
        let max_column = u16::try_from(new_columns.saturating_sub(1)).unwrap_or(u16::MAX);
        self.max_row = self.max_row.max(max_row);
        self.max_col = self.max_col.max(max_column);
        Ok(())
    }

    fn insert(
        &mut self,
        row: u16,
        column: u16,
        value: litchi_core::sheet::CellValue,
        limits: SourceBackedLimits,
        cell_budget: &mut TextCellBudget,
    ) -> Result<()> {
        self.update_extent(
            u64::from(row).saturating_add(1),
            u64::from(column).saturating_add(1),
            cell_budget,
        )?;
        let old_bytes = self
            .cells
            .get(&(row, column))
            .map(retained_text_bytes)
            .unwrap_or(0);
        let new_bytes = retained_text_bytes(&value);
        // `let ... else` rather than `ok_or`: the limit value is built only on
        // the path that returns it. `ok_or` builds it, and drops it again, on
        // every cell of every text extraction, and clippy's
        // `unnecessary_lazy_evaluations` rejects the `ok_or_else` spelling.
        let Some(retained) = self
            .retained_text_bytes
            .checked_sub(old_bytes)
            .and_then(|bytes| bytes.checked_add(new_bytes))
        else {
            return Err(SourceBackedError::ResourceLimit {
                resource: "text bytes",
                observed: u64::MAX,
                maximum: limits.max_text_bytes,
            });
        };
        if retained > limits.max_text_bytes {
            return Err(SourceBackedError::ResourceLimit {
                resource: "text bytes",
                observed: retained,
                maximum: limits.max_text_bytes,
            });
        }

        let is_new = !self.cells.contains_key(&(row, column));
        if is_new {
            cell_budget.charge_stored()?;
            let Some(observed) = self.cells.len().checked_add(1) else {
                return Err(SourceBackedError::ResourceLimit {
                    resource: "text cells",
                    observed: u64::MAX,
                    maximum: limits.max_text_cells as u64,
                });
            };
            if observed > limits.max_text_cells {
                return Err(SourceBackedError::ResourceLimit {
                    resource: "text cells",
                    observed: observed as u64,
                    maximum: limits.max_text_cells as u64,
                });
            }
            self.cells
                .try_reserve(1)
                .map_err(|_error| SourceBackedError::Allocation {
                    resource: "source-backed text cells",
                    requested: 1,
                })?;
        }

        let _ = self.cells.insert((row, column), value);
        self.retained_text_bytes = retained;
        Ok(())
    }
}

fn retained_text_bytes(value: &litchi_core::sheet::CellValue) -> u64 {
    match value {
        litchi_core::sheet::CellValue::String(value)
        | litchi_core::sheet::CellValue::Error(value) => {
            u64::try_from(value.len()).unwrap_or(u64::MAX)
        },
        litchi_core::sheet::CellValue::Formula {
            formula,
            cached_value,
            ..
        } => u64::try_from(formula.len())
            .unwrap_or(u64::MAX)
            .saturating_add(
                cached_value
                    .as_deref()
                    .map(retained_text_bytes)
                    .unwrap_or(0),
            ),
        litchi_core::sheet::CellValue::Empty
        | litchi_core::sheet::CellValue::Bool(_)
        | litchi_core::sheet::CellValue::Int(_)
        | litchi_core::sheet::CellValue::Float(_)
        | litchi_core::sheet::CellValue::DateTime(_) => 0,
    }
}

impl SourceBackedWorkbook {
    /// Returns the exact shared CFB view retained by this source owner.
    ///
    /// This crate-private handoff lets the canonical XLS package owner adopt
    /// the same source catalog and provenance without accepting a separately
    /// supplied, potentially forged CFB/source pair.
    pub(crate) fn shared_cfb(&self) -> Arc<SharedOleFile> {
        Arc::clone(&self.inner.cfb)
    }

    /// Returns the finite limits retained when this source owner was opened.
    pub(crate) fn retained_limits(&self) -> SourceBackedLimits {
        self.inner.limits
    }

    /// Returns the formatting-defect policy retained when this source owner
    /// was opened.
    pub(crate) fn retained_leniency(&self) -> Leniency {
        self.inner.leniency
    }

    /// Returns the external-link bounds retained when this source owner was
    /// opened.
    pub(crate) fn retained_external_link_limits(&self) -> crate::ExternalLinkLimits {
        self.inner.external_link_limits
    }

    /// Opens a positional source with default finite limits.
    pub fn from_read_at(source: Arc<dyn ReadAt>) -> Result<Self> {
        Self::from_read_at_with_options(source, SourceBackedOptions::default())
    }

    /// Opens a positional source with explicit options.
    pub fn from_read_at_with_options(
        source: Arc<dyn ReadAt>,
        options: SourceBackedOptions,
    ) -> Result<Self> {
        let limits = options.limits_value();
        limits.validate()?;
        let cfb_limits =
            SharedOleFileLimits::new(limits.max_input_bytes).map_err(SourceBackedError::Cfb)?;
        let cfb = SharedOleFile::open(Arc::clone(&source), cfb_limits)
            .map_err(SourceBackedError::from)?;
        Self::from_shared_ole_file_with_options(Arc::new(cfb), options)
    }

    /// Opens a filesystem path through the positional `FileSource` adapter.
    #[cfg(any(unix, windows))]
    pub fn open(path: impl AsRef<Path>) -> Result<Self> {
        let source = Arc::new(FileSource::open(path).map_err(SourceBackedError::Io)?);
        Self::from_read_at(source)
    }

    /// Opens a filesystem path with explicit options.
    #[cfg(any(unix, windows))]
    pub fn open_with_options(path: impl AsRef<Path>, options: SourceBackedOptions) -> Result<Self> {
        let source = Arc::new(FileSource::open(path).map_err(SourceBackedError::Io)?);
        Self::from_read_at_with_options(source, options)
    }

    /// Extracts all ordinary worksheet text through the bounded source-backed
    /// projection. The returned string retains the legacy trailing newline.
    pub fn text(&self) -> Result<String> {
        self.text_impl(None)
    }

    /// Extracts all ordinary worksheet text with cooperative cancellation.
    pub fn text_with_execution(&self, execution: &ExecutionContext) -> Result<String> {
        self.text_impl(Some(execution))
    }

    /// Streams ordinary worksheet rows to a caller-owned sink.
    ///
    /// Each logical row is one paragraph-like object. Cells are emitted in a
    /// dense rectangular range with tab separators. The standard text-output
    /// policy controls object separators, empty rows, and output limits; this
    /// method does not append a terminal separator.
    pub fn write_text_to<W: Write + ?Sized>(
        &self,
        output: &mut W,
        options: TextOutputOptions<'_>,
    ) -> std::result::Result<TextOutputReport, TextOutputError<SourceBackedError>> {
        self.write_text_to_impl(output, options, None, false)
    }

    /// Streams ordinary worksheet rows and the package-compatible terminal
    /// newline through a caller-owned sink.
    pub(crate) fn write_text_to_with_terminal_newline<W: Write + ?Sized>(
        &self,
        output: &mut W,
        options: TextOutputOptions<'_>,
    ) -> std::result::Result<TextOutputReport, TextOutputError<SourceBackedError>> {
        self.write_text_to_impl(output, options, None, true)
    }

    /// Streams ordinary worksheet rows with cooperative cancellation.
    pub fn write_text_to_with_execution<W: Write + ?Sized>(
        &self,
        output: &mut W,
        options: TextOutputOptions<'_>,
        execution: &ExecutionContext,
    ) -> std::result::Result<TextOutputReport, TextOutputError<SourceBackedError>> {
        self.write_text_to_impl(output, options, Some(execution), false)
    }

    fn text_impl(&self, execution: Option<&ExecutionContext>) -> Result<String> {
        let result = self
            .text_output_with_options(TextOutputOptions::default(), execution)
            .map_err(|error| {
                let allocation = None;
                map_text_output_error(error, allocation)
            });
        self.finish_deferred(result)
    }

    /// Extract ordinary worksheet text with caller-selected output and cell
    /// work ceilings.
    pub fn text_with_options(
        &self,
        options: TextOutputOptions<'_>,
    ) -> std::result::Result<String, TextOutputError<SourceBackedError>> {
        self.finish_deferred_text(self.text_output_with_options(options, None))
    }

    fn finish_deferred_text<T>(
        &self,
        result: std::result::Result<T, TextOutputError<SourceBackedError>>,
    ) -> std::result::Result<T, TextOutputError<SourceBackedError>> {
        if self.inner.needs_source_fence()
            && let Err(source) = self.inner.ensure_current()
        {
            let progress = result
                .as_ref()
                .err()
                .map(TextOutputError::progress)
                .unwrap_or_default();
            return Err(TextOutputError::Document { source, progress });
        }
        result
    }

    fn text_output_with_options(
        &self,
        options: TextOutputOptions<'_>,
        execution: Option<&ExecutionContext>,
    ) -> std::result::Result<String, TextOutputError<SourceBackedError>> {
        let mut collector = FallibleTextCollector::default();
        let report = match self.write_text_to_impl(&mut collector, options, execution, false) {
            Ok(report) => report,
            Err(error) => {
                if let TextOutputError::Sink { source, progress } = error {
                    if let Some(allocation) = collector.allocation.take() {
                        return Err(TextOutputError::Document {
                            source: allocation,
                            progress,
                        });
                    }
                    return Err(TextOutputError::Sink { source, progress });
                }
                return Err(error);
            },
        };
        if report.objects_written() != 0 {
            let owner = self
                .effective_inner()
                .map_err(|source| TextOutputError::Document {
                    source,
                    progress: report,
                })?;
            check_text_state(&owner, execution).map_err(|source| TextOutputError::Document {
                source,
                progress: report,
            })?;
            collector
                .push_terminal_newline(report.bytes_written(), options.max_output_bytes())
                .map_err(|source| TextOutputError::Document {
                    source,
                    progress: report,
                })?;
            check_text_state(&owner, execution).map_err(|source| TextOutputError::Document {
                source,
                progress: report,
            })?;
        }
        self.effective_inner()
            .and_then(|owner| owner.ensure_current())
            .map_err(|source| TextOutputError::Document {
                source,
                progress: report,
            })?;
        String::from_utf8(collector.take_bytes()).map_err(|_error| TextOutputError::Document {
            source: SourceBackedError::InvalidData("text output was not UTF-8".into()),
            progress: report,
        })
    }

    fn write_text_to_impl<W: Write + ?Sized>(
        &self,
        output: &mut W,
        options: TextOutputOptions<'_>,
        execution: Option<&ExecutionContext>,
        append_terminal_newline: bool,
    ) -> std::result::Result<TextOutputReport, TextOutputError<SourceBackedError>> {
        let failure = Arc::new(Mutex::new(None));
        let owner = match self.effective_inner() {
            Ok(owner) => owner,
            Err(source) => {
                let writer = SequentialTextWriter::new(output, options);
                return Err(writer.document_error(source));
            },
        };
        let mut checked_output = SourceCheckedTextSink {
            output,
            owner: &owner,
            execution,
            failure: Arc::clone(&failure),
        };
        let mut writer = SequentialTextWriter::new(&mut checked_output, options);
        let conversion = (|| {
            check_text_state(&owner, execution).map_err(|source| writer.document_error(source))?;
            let refs = owner
                .workbook_path
                .iter()
                .map(String::as_str)
                .collect::<Vec<_>>();
            // One shared-string resolver for the whole document. Its chain
            // position carries across sheets because every sheet resolves out
            // of the same string table; a position that does not apply to a
            // resolve is discarded by the reader, which then walks cold.
            let mut strings = SharedStringResolver::new(&owner, &refs);
            // One worksheet-region chain position for the whole document,
            // disjoint from the resolver's. `BoundSheet8` positions ascend, so
            // each sheet's cursor resumes from the previous sheet's start
            // instead of re-walking the chain from the stream's first sector;
            // a position that does not apply is discarded by the reader, which
            // then walks cold exactly as before.
            let mut sheet_chain = owner.cfb.chain_hint();
            let mut cell_budget = TextCellBudget::new(options.max_cells(), options.sheet_layout());
            // An automatic layout holds the worksheets read while their dense
            // rectangles fit, and writes them densely once every worksheet
            // fits, or sparsely from the first that does not.
            // The held worksheets' cell text is charged against the output
            // byte limit: whichever layout applies writes all of it, so a
            // workbook past the limit fails before more is held.
            let mut held: Vec<(&str, SourceTextSheet)> = Vec::new();
            let mut held_text_bytes = 0_u64;
            for sheet in owner
                .sheets
                .iter()
                .filter(|sheet| sheet.worksheet_index.is_some())
            {
                check_text_state(&owner, execution)
                    .map_err(|source| writer.document_error(source))?;
                let mut collected = scan_text_sheet(
                    &owner,
                    sheet,
                    &refs,
                    execution,
                    &mut cell_budget,
                    &mut strings,
                    &mut sheet_chain,
                )
                .map_err(|source| writer.document_error(source))?;
                if collected.charged_rows == 0 {
                    collected
                        .update_extent(1, 1, &mut cell_budget)
                        .map_err(|source| writer.document_error(source))?;
                }
                check_text_state(&owner, execution)
                    .map_err(|source| writer.document_error(source))?;
                match options.sheet_layout() {
                    SheetTextLayout::Dense => write_text_sheet(&collected, &mut writer, execution)?,
                    SheetTextLayout::Sparse => {
                        write_sparse_text_sheet(&sheet.name, &collected, &mut writer, execution)?;
                    },
                    _ if cell_budget.sparse() => {
                        for (name, held) in held.drain(..) {
                            write_sparse_text_sheet(name, &held, &mut writer, execution)?;
                        }
                        write_sparse_text_sheet(&sheet.name, &collected, &mut writer, execution)?;
                    },
                    _ => {
                        held_text_bytes =
                            held_text_bytes.saturating_add(collected.retained_text_bytes);
                        if held_text_bytes > options.max_output_bytes() {
                            return Err(TextOutputError::Limit {
                                limit: litchi_core::TextOutputLimit::new(
                                    litchi_core::TextOutputLimitKind::OutputBytes,
                                    held_text_bytes,
                                    options.max_output_bytes(),
                                ),
                                progress: writer.progress(),
                            });
                        }
                        held.try_reserve(1).map_err(|_error| {
                            writer.document_error(SourceBackedError::Allocation {
                                resource: "source-backed text worksheets",
                                requested: 1,
                            })
                        })?;
                        held.push((&sheet.name, collected));
                    },
                }
            }
            for (_, held) in held.drain(..) {
                write_text_sheet(&held, &mut writer, execution)?;
            }
            if append_terminal_newline {
                writer.write_terminal_newline()?;
            }
            Ok::<(), TextOutputError<SourceBackedError>>(())
        })();

        let progress = writer.progress();
        let original_freshness = if self.inner.needs_source_fence() {
            self.inner.ensure_current().err()
        } else {
            None
        };
        let source = original_freshness
            .or_else(|| take_source_text_failure(&failure))
            .or_else(|| execution.and_then(|context| context.check().err().map(Into::into)))
            .or_else(|| owner.ensure_current().err());
        if let Some(source) = source {
            return Err(TextOutputError::Document { source, progress });
        }
        conversion.map(|()| writer.finish())
    }

    /// Advanced compatibility adapter to the existing eager semantic owner.
    ///
    /// This fallback reads the original positional source once, rather than
    /// reopening the path or exposing raw CFB bytes. The copy is bounded by
    /// [`SourceBackedLimits::max_materialize_bytes`]. It is not ordinary
    /// source-backed CRUD; callers should prefer the source-backed selectors
    /// when they do not specifically need the eager `raw::Reader` API.
    pub fn materialize_eager(&self) -> Result<Reader<Cursor<Vec<u8>>>> {
        self.materialize_eager_impl(None)
    }

    /// Advanced compatibility adapter with cooperative cancellation checks.
    ///
    /// Cancellation is checked before the copy, between bounded source reads,
    /// and before and after eager semantic parsing. The existing eager parser
    /// is not execution-aware, so cancellation cannot interrupt it mid-parse;
    /// its in-memory input is bounded by `max_materialize_bytes` and a final
    /// cancellation check runs after parsing.
    pub fn materialize_eager_with_execution(
        &self,
        execution: &ExecutionContext,
    ) -> Result<Reader<Cursor<Vec<u8>>>> {
        self.materialize_eager_impl(Some(execution))
    }

    fn materialize_eager_impl(
        &self,
        execution: Option<&ExecutionContext>,
    ) -> Result<Reader<Cursor<Vec<u8>>>> {
        let result = self.materialize_eager_inner(execution);
        self.finish_deferred(result)
    }

    fn materialize_eager_inner(
        &self,
        execution: Option<&ExecutionContext>,
    ) -> Result<Reader<Cursor<Vec<u8>>>> {
        let owner = self.effective_inner()?;
        if let Some(execution) = execution {
            execution.check()?;
        }
        owner.ensure_current()?;
        let source_len = owner.source.len()?;
        owner.ensure_current()?;
        if source_len > owner.limits.max_materialize_bytes {
            return Err(SourceBackedError::ResourceLimit {
                resource: "materialization bytes",
                observed: source_len,
                maximum: owner.limits.max_materialize_bytes,
            });
        }
        let length =
            usize::try_from(source_len).map_err(|_error| SourceBackedError::ResourceLimit {
                resource: "materialization address space",
                observed: source_len,
                maximum: u64::try_from(usize::MAX).unwrap_or(u64::MAX),
            })?;
        let mut bytes = allocate_materialization_buffer(length, source_len)?;

        let mut offset = 0_usize;
        while offset < length {
            if let Some(execution) = execution {
                execution.check()?;
            }
            let count = (length - offset).min(MATERIALIZE_CHUNK_BYTES);
            let mut filled = 0_usize;
            while filled < count {
                if let Some(execution) = execution {
                    execution.check()?;
                }
                let read = match owner.source.read_at(
                    u64::try_from(offset + filled).map_err(|_error| {
                        SourceBackedError::InvalidData(
                            "materialization offset does not fit u64".into(),
                        )
                    })?,
                    &mut bytes[offset + filled..offset + count],
                ) {
                    Ok(read) => read,
                    Err(error) => {
                        owner.ensure_current()?;
                        return Err(SourceBackedError::Io(error));
                    },
                };
                if read == 0 {
                    owner.ensure_current()?;
                    return Err(SourceBackedError::InvalidData(
                        "source ended during eager materialization".into(),
                    ));
                }
                let remaining = count - filled;
                if read > remaining {
                    owner.ensure_current()?;
                    return Err(SourceBackedError::InvalidData(
                        "source returned more bytes than requested".into(),
                    ));
                }
                filled += read;
                owner.ensure_current()?;
            }
            offset += count;
        }

        if let Some(execution) = execution {
            execution.check()?;
        }
        owner.ensure_current()?;
        // This owner was admitted under SourceBackedLimits. Preserve its
        // physical CFB input ceiling during materialization instead of
        // introducing the eager reader's separate default SourceLimits after
        // copying the input. The worksheet scan budget is intentionally not
        // adapted here: it is a logical positional-read policy and must not
        // become the per-entry CFB stream ceiling used by raw codecs.
        let selected = owner.cfb.limits();
        let cfb_limits = litchi_cfb::OleFileLimits::new(selected.max_input_bytes())?
            .with_max_directory_bytes(selected.max_directory_bytes())?
            .with_max_allocation_table_bytes(selected.max_allocation_table_bytes())?;
        let source_limits = crate::SourceLimits::from_physical_profile(
            owner.limits.max_input_bytes,
        )
        .map_err(|error| match error {
            Error::InvalidLimit { value, maximum, .. } => SourceBackedError::ResourceLimit {
                resource: "raw source input bytes",
                observed: value,
                maximum,
            },
            _ => SourceBackedError::InvalidData(
                "source-backed raw physical profile is invalid".into(),
            ),
        })?;
        let parsed = litchi_cfb::OleFile::open(Cursor::new(bytes), cfb_limits)
            .map_err(Error::from)
            .and_then(|ole| {
                Reader::from_admitted_ole_file(
                    ole,
                    crate::OpenOptions::default()
                        .source_limits(source_limits)
                        .leniency(owner.leniency)
                        .external_link_limits(owner.external_link_limits),
                )
            });
        let workbook = match parsed {
            Ok(workbook) => workbook,
            Err(error) => {
                owner.ensure_current()?;
                return Err(SourceBackedError::Parse(error));
            },
        };
        if let Some(execution) = execution {
            execution.check()?;
        }
        owner.ensure_current()?;
        Ok(workbook)
    }

    /// Adopts an already-indexed positional CFB file.
    pub(crate) fn from_shared_ole_file_with_options(
        cfb: Arc<SharedOleFile>,
        options: SourceBackedOptions,
    ) -> Result<Self> {
        let limits = options.limits_value();
        limits.validate()?;
        let source = cfb.source_arc();
        // `SharedOleFile::source_version` already observes the source this view
        // was opened over and refuses when it has moved, and `source` is that
        // same object (`source_arc`). An `ensure_current_parts` call here would
        // observe it a second time with nothing in between -- no source byte is
        // consumed, and the captured-version equality it also checks is this
        // very value -- so it would re-prove what this line proved. The same
        // pair is collapsed inside `ensure_current_parts` itself.
        let expected_version = cfb.source_version().map_err(SourceBackedError::from)?;
        let file_size = cfb.file_size();
        if file_size > limits.max_input_bytes {
            return Err(SourceBackedError::ResourceLimit {
                resource: "input bytes",
                observed: file_size,
                maximum: limits.max_input_bytes,
            });
        }
        let (workbook_path, workbook_stream_len) =
            select_workbook_stream(&cfb, &source, expected_version)?;
        let mut parsed = parse_globals(
            &cfb,
            &workbook_path,
            workbook_stream_len,
            limits,
            options.leniency_value(),
            options.external_link_limits_value(),
        )?;
        validate_sheet_offsets(workbook_stream_len, parsed.global_end, &mut parsed.sheets)?;
        let mut worksheet_names = Vec::new();
        for sheet in &parsed.sheets {
            if sheet.kind == SheetKind::WorksheetOrDialog {
                worksheet_names.try_reserve(1).map_err(|_error| {
                    SourceBackedError::InvalidData("worksheet name allocation failed".into())
                })?;
                worksheet_names.push(sheet.name.clone());
            }
        }
        let cache_sheet_count = parsed.sheets.len();
        // Container repairs come first: the compound-file reader applied them
        // while the positional index was built, before any BIFF record was
        // read. The owner never reads the metadata property-set streams (its
        // open reads each globals byte once and nothing else), so it records
        // no `Defect::PropertySet` entries; a caller that reads the metadata
        // folds them in with `ToleranceReport::append_property_sets`.
        let mut tolerance = ToleranceReport::default();
        tolerance.append_container(cfb.tolerance_report());
        tolerance.absorb(parsed.tolerance);
        let inner = Arc::new(SourceInner {
            source,
            cfb,
            expected_version,
            source_fence: None,
            workbook_path: workbook_path.into_boxed_slice().into(),
            workbook_stream_len,
            sheets: parsed.sheets.into(),
            worksheet_names: worksheet_names.into_boxed_slice(),
            sst: Arc::new(parsed.sst),
            formatting: Arc::new(parsed.formatting),
            settings: parsed.settings,
            styles: parsed.styles.map(Arc::new),
            encoding: parsed.encoding,
            limits,
            leniency: options.leniency_value(),
            external_link_limits: options.external_link_limits_value(),
            query_cache: Arc::new(QueryIndexCache::new(
                limits.max_query_index_bytes,
                cache_sheet_count,
            )),
            tolerance: Mutex::new(tolerance),
            cursor_checks: (0..cache_sheet_count).map(|_| OnceLock::new()).collect(),
            pending: None,
            materialized: OnceLock::new(),
            deferred: false,
        });
        inner.ensure_current()?;
        Ok(Self { inner })
    }

    /// Publishes a fixed-width cell overlay without opening the composed
    /// workbook until a semantic read needs it. The numeric cell publisher
    /// has already validated the target over a positional reader, so retaining
    /// the original parsed globals is sufficient for the write-only path.
    pub(crate) fn committed_deferred(&self, plan: ValidatedOverlayPlan) -> Result<Self> {
        if plan.is_noop() {
            return Ok(self.clone());
        }
        Ok(Self {
            inner: Arc::new(self.inner.clone_for_pending(Arc::new(plan))),
        })
    }

    /// Returns the owner whose parsed globals and worksheet scans describe the
    /// bytes this handle reads. A committed source-backed owner keeps the
    /// original globals during `commit`; the composed CFB is opened once when
    /// the first semantic read asks for it. Publication and replay continue to
    /// use the retained pending plan directly.
    fn effective_inner(&self) -> Result<Arc<SourceInner>> {
        effective_inner(&self.inner)
    }

    /// Finish an operation that read a deferred or handed-off target with a
    /// fence on the original dynamic source. The composed target maps its
    /// source-change error to I/O, so this trailing fence promotes an
    /// in-flight mutation to the typed source-change error. Ordinary owners
    /// keep their existing operation fences and pay no extra observation.
    fn finish_deferred<T>(&self, result: Result<T>) -> Result<T> {
        if self.inner.needs_source_fence() {
            self.inner.ensure_current()?;
        }
        result
    }

    /// Finish a retained workbook projection. Metadata and worksheet catalog
    /// lookups need a target fence on ordinary owners; cell queries already
    /// fence their target internally, so callers mark those as complete. A
    /// deferred or handed-off owner always fences the retained original
    /// source instead.
    fn finish_projection<T>(
        &self,
        owner: &SourceInner,
        result: Result<T>,
        target_already_fenced: bool,
    ) -> Result<T> {
        if self.inner.needs_source_fence() {
            self.inner.ensure_current()?;
        } else if !target_already_fenced {
            owner.ensure_current()?;
        }
        result
    }

    pub(crate) fn materialized(&self) -> Result<Self> {
        let inner = self.effective_inner()?;
        let inner = if self.inner.deferred {
            let source_fence = self
                .inner
                .handoff_source_fence()
                .expect("a deferred source-backed owner always has an original-source fence");
            Arc::new(inner.clone_with_source_fence(source_fence))
        } else {
            inner
        };
        self.finish_deferred(Ok(Self { inner }))
    }

    /// Whether two handles are shares of one opened (or committed) workbook.
    pub(crate) fn same_workbook(&self, other: &Self) -> bool {
        Arc::ptr_eq(&self.inner, &other.inner)
    }

    /// Authenticate the exact artifact this owner would publish without
    /// retaining a second workbook buffer. The identity includes the complete
    /// artifact length and SHA-256 digest. Committed owners stream their
    /// checked overlay; opened owners use the CFB identity scan bracketed by
    /// the owner source fences.
    pub(crate) fn replay_identity(&self) -> crate::Result<(u64, ArtifactFingerprint)> {
        self.ensure_current()
            .map_err(crate::source_backed::workbook_error)?;
        let identity = (|| {
            Ok::<_, Error>(match &self.inner.pending {
                Some(plan) => {
                    let mut sink = io::sink();
                    let fingerprint = plan
                        .write_to(&mut sink)
                        .map_err(crate::source_backed::overlay_error)?
                        .target_fingerprint();
                    (plan.operation_shape().source_bytes, fingerprint)
                },
                None => {
                    let first = self
                        .inner
                        .cfb
                        .caller_bracketed_identity_fingerprint()
                        .map_err(crate::source_backed::overlay_error)?;
                    let second = self
                        .inner
                        .cfb
                        .caller_bracketed_identity_fingerprint()
                        .map_err(crate::source_backed::overlay_error)?;
                    if first != second {
                        return Err(Error::Io(io::Error::other(
                            "source changed during source-backed replay",
                        )));
                    }
                    (self.inner.cfb.file_size(), first)
                },
            })
        })();
        if self.inner.needs_source_fence() || identity.is_ok() {
            self.ensure_current()
                .map_err(crate::source_backed::workbook_error)?;
        }
        identity
    }

    pub(crate) fn pending_plan(&self) -> Option<&ValidatedOverlayPlan> {
        self.inner.pending.as_deref()
    }

    /// Rebase a source-backed overlay onto this workbook's source and policy.
    pub(crate) fn rebase_plan(
        &self,
        plan: &ValidatedOverlayPlan,
        inverse: bool,
    ) -> crate::Result<Self> {
        let plan = if inverse {
            plan.inverse_rebased_to(&self.inner.cfb)
        } else {
            plan.rebase_to(&self.inner.cfb)
        }
        .map_err(crate::source_backed::overlay_error)?;
        self.committed_deferred(plan)
            .map_err(crate::source_backed::workbook_error)
    }

    /// Streams this workbook's exact bytes: the source for an opened
    /// workbook, the checked overlay output for a committed one. A committed
    /// workbook returns the overlay publication report.
    ///
    /// # Errors
    ///
    /// Returns a source-changed, overlay or sink error; a sink failure may
    /// leave a prefix in the sink.
    pub fn write_to<W: Write>(
        &self,
        writer: &mut W,
    ) -> std::result::Result<Option<litchi_cfb::PublishReport>, crate::source_backed::OutputError>
    {
        match &self.inner.pending {
            Some(plan) => {
                self.ensure_current().map_err(source_output_error)?;
                let result = plan.write_to(writer);
                let freshness = self.ensure_current();
                match freshness {
                    Err(error) => Err(source_output_error(error)),
                    Ok(()) => result.map(Some).map_err(Into::into),
                }
            },
            None => {
                crate::Package::from_source(self.clone())?.write_to(writer)?;
                Ok(None)
            },
        }
    }

    /// Atomically replaces `path` with this workbook's exact bytes.
    ///
    /// # Errors
    ///
    /// As [`Self::write_to`], plus the atomic-rename errors.
    pub fn save(
        &self,
        path: impl AsRef<Path>,
    ) -> std::result::Result<Option<litchi_cfb::PublishReport>, crate::source_backed::OutputError>
    {
        self.save_with_durability(path, litchi_core::Durability::Full)
    }

    /// [`Self::save`] at a caller-chosen durability.
    ///
    /// # Errors
    ///
    /// As [`Self::save`].
    pub fn save_with_durability(
        &self,
        path: impl AsRef<Path>,
        durability: litchi_core::Durability,
    ) -> std::result::Result<Option<litchi_cfb::PublishReport>, crate::source_backed::OutputError>
    {
        match &self.inner.pending {
            Some(plan) => {
                self.ensure_current().map_err(source_output_error)?;
                let result = plan.save_with_durability(path, durability);
                let freshness = self.ensure_current();
                match freshness {
                    Err(error) => Err(source_output_error(error)),
                    Ok(()) => result.map(Some).map_err(Into::into),
                }
            },
            None => {
                crate::Package::from_source(self.clone())?
                    .save_with_durability(path, durability)?;
                Ok(None)
            },
        }
    }

    /// Repairs this owner has applied so far, in discovery order.
    ///
    /// The report opens with every repair the workbook-globals parse made and
    /// grows as lazy worksheet scans repair cell-XF references the way Excel
    /// does; a clean report means everything read so far conformed. The
    /// returned snapshot reads only retained in-memory state, so unlike the
    /// metadata queries it performs no source-consistency fence. See
    /// [`crate::ToleranceReport`].
    #[must_use]
    pub fn tolerance_report(&self) -> ToleranceReport {
        self.inner
            .tolerance
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner())
            .clone()
    }

    /// Number of all workbook tabs, including chart and macro sheets.
    pub fn sheet_count(&self) -> Result<usize> {
        self.metadata(|inner| inner.sheets.len())
    }

    /// Select one workbook tab by its semantic name or checked zero-based
    /// position and return its owned catalog metadata.
    ///
    /// The position is in the complete `BoundSheet8` tab catalog, while the
    /// metadata's optional worksheet index remains the ordinal used by the
    /// worksheet payload APIs.
    pub fn sheet<'a>(
        &self,
        selector: impl Into<litchi_core::selector::Selector<'a, std::convert::Infallible>>,
    ) -> Result<Option<crate::SheetMetadata>> {
        let selector = selector.into();
        self.metadata(|inner| {
            let sheet = match selector {
                litchi_core::selector::Selector::Name(name) => inner
                    .sheets
                    .iter()
                    .find(|sheet| crate::sheet_name::equivalent(&sheet.name, name.as_ref())),
                litchi_core::selector::Selector::Position(position) => {
                    inner.sheets.get(position.get())
                },
                litchi_core::selector::Selector::Id(id) => match id {},
                _ => {
                    return Err(SourceBackedError::InvalidData(
                        "unsupported sheet selector".into(),
                    ));
                },
            };
            Ok(sheet.map(|sheet| {
                crate::SheetMetadata::from_parts(
                    sheet.workbook_index,
                    sheet.name.clone(),
                    sheet.visibility,
                    sheet.kind,
                    sheet.worksheet_index,
                )
            }))
        })?
    }

    /// Complete workbook-tab metadata, including non-worksheet tabs.
    ///
    /// Metadata access retains the source-version fence without parsing any
    /// worksheet payload. Parsed worksheet indices use the same ordinal as
    /// `worksheet_by_index`; tab indices remain in complete workbook order.
    pub fn sheet_metadata(&self) -> Result<Vec<crate::SheetMetadata>> {
        self.metadata(|inner| {
            inner
                .sheets
                .iter()
                .map(|sheet| {
                    crate::SheetMetadata::from_parts(
                        sheet.workbook_index,
                        sheet.name.clone(),
                        sheet.visibility,
                        sheet.kind,
                        sheet.worksheet_index,
                    )
                })
                .collect()
        })
    }

    /// Number of ordinary worksheet tabs.
    pub fn worksheet_count(&self) -> Result<usize> {
        self.metadata(|inner| inner.worksheet_names.len())
    }

    /// Names of ordinary worksheet tabs in worksheet-index order.
    pub fn worksheet_names(&self) -> Result<Vec<String>> {
        self.metadata(|inner| inner.worksheet_names.to_vec())
    }

    /// Metadata descriptors for ordinary worksheet tabs.
    pub fn worksheet_descriptors(&self) -> Result<Vec<SourceBackedWorksheetDescriptor>> {
        self.metadata(|inner| descriptors(&inner.sheets))
    }

    /// Alias returning the ordinary worksheet descriptors in tab order.
    pub fn sheets(&self) -> Result<Vec<SourceBackedWorksheetDescriptor>> {
        self.worksheet_descriptors()
    }

    /// Returns one ordinary worksheet descriptor by zero-based index.
    pub fn worksheet_descriptor(
        &self,
        index: usize,
    ) -> Result<Option<SourceBackedWorksheetDescriptor>> {
        self.metadata(|inner| {
            inner
                .sheets
                .iter()
                .find(|sheet| sheet.worksheet_index == Some(index))
                .map(|sheet| SourceBackedWorksheetDescriptor {
                    index,
                    workbook_index: sheet.workbook_index,
                    name: sheet.name.clone(),
                    visibility: sheet.visibility,
                    kind: sheet.kind,
                })
        })
    }

    /// Returns one ordinary worksheet by zero-based worksheet index.
    pub fn worksheet_by_index(&self, index: usize) -> Result<Option<SourceBackedWorksheet>> {
        let owner = self.effective_inner()?;
        let sheet_index = owner
            .sheets
            .iter()
            .position(|sheet| sheet.worksheet_index == Some(index));
        let result = Ok(sheet_index.map(|sheet_index| SourceBackedWorksheet {
            // Keep the deferred publication owner on the projection. Its
            // effective target is a cache, while the original owner carries
            // the dynamic-source freshness fence.
            owner: Arc::clone(&self.inner),
            sheet_index,
        }));
        self.finish_projection(&owner, result, false)
    }

    /// Alias for [`Self::worksheet_by_index`].
    pub fn worksheet(&self, index: usize) -> Result<Option<SourceBackedWorksheet>> {
        self.worksheet_by_index(index)
    }

    /// Returns one ordinary worksheet by case-insensitive name.
    pub fn worksheet_by_name(&self, name: &str) -> Result<Option<SourceBackedWorksheet>> {
        let owner = self.effective_inner()?;
        let sheet_index = owner.sheets.iter().position(|sheet| {
            sheet.worksheet_index.is_some() && crate::sheet_name::equivalent(&sheet.name, name)
        });
        let result = Ok(sheet_index.map(|sheet_index| SourceBackedWorksheet {
            owner: Arc::clone(&self.inner),
            sheet_index,
        }));
        self.finish_projection(&owner, result, false)
    }

    /// Iterates ordinary worksheet handles without reading worksheet payloads.
    pub fn worksheets(&self) -> Result<Vec<SourceBackedWorksheet>> {
        let owner = self.effective_inner()?;
        let worksheets = owner
            .sheets
            .iter()
            .enumerate()
            .filter_map(|(sheet_index, sheet)| {
                sheet.worksheet_index.map(|_| SourceBackedWorksheet {
                    owner: Arc::clone(&self.inner),
                    sheet_index,
                })
            })
            .collect();
        self.finish_projection(&owner, Ok(worksheets), false)
    }

    /// Looks up one cell by worksheet index and zero-based coordinates.
    pub fn cell_by_index(
        &self,
        worksheet_index: usize,
        row: u32,
        column: u32,
    ) -> Result<Option<SourceBackedCell>> {
        // The cell query owns the target's trailing fence; a deferred
        // owner adds the original-source fence below so an in-flight
        // mutation is not reported as composed-source I/O. A missing
        // worksheet still checks before it reports.
        let owner = self.effective_inner()?;
        let Some(sheet_index) = owner
            .sheets
            .iter()
            .position(|sheet| sheet.worksheet_index == Some(worksheet_index))
        else {
            let result = Err(SourceBackedError::WorksheetNotFound(
                worksheet_index.to_string(),
            ));
            return self.finish_projection(&owner, result, false);
        };
        let result = query_cell(&owner, sheet_index, row, column, None);
        self.finish_projection(&owner, result, true)
    }

    /// Whether any shared string has a formatting run. The retained
    /// globals already contain this information before any worksheet read.
    #[must_use]
    pub(crate) fn has_rich_strings(&self) -> bool {
        !self.inner.sst.rich.is_empty()
    }

    /// Whether a slot in the retained SST has any formatting runs.
    /// This reads no worksheet data and performs no source access.
    #[must_use]
    pub(crate) fn is_rich_string(&self, index: u32) -> bool {
        self.inner
            .sst
            .rich
            .binary_search_by_key(&index, |entry| entry.0)
            .is_ok()
    }

    /// Split a LabelSst cell's text using its shared string slot and XF index.
    /// Plain entries have no run children. Invalid boundaries are ignored.
    ///
    /// # Errors
    /// Returns a source-change error when the source no longer matches.
    pub fn shared_string_runs<'a>(
        &self,
        index: u32,
        text: &'a str,
        xf: u16,
    ) -> Result<Vec<(&'a str, u16)>> {
        self.metadata(|inner| Self::split_string(inner, index, text, xf))
    }

    /// Split text already read from a worksheet using the retained SST.
    ///
    /// This operation uses only immutable metadata and performs no source
    /// check for a materialized workbook. Callers that need to detect a
    /// change to the underlying file must check the source after their walk.
    ///
    /// # Errors
    /// A deferred workbook can fail to materialize its edited globals.
    pub fn retained_string_runs<'a>(
        &self,
        index: u32,
        text: &'a str,
        xf: u16,
    ) -> Result<Vec<(&'a str, u16)>> {
        if self.inner.deferred {
            return self.shared_string_runs(index, text, xf);
        }
        Ok(Self::split_string(&self.inner, index, text, xf))
    }

    fn split_string<'a>(
        inner: &SourceInner,
        index: u32,
        text: &'a str,
        xf: u16,
    ) -> Vec<(&'a str, u16)> {
        let rich = &inner.sst.rich;
        let Ok(pos) = rich.binary_search_by_key(&index, |entry| entry.0) else {
            return Vec::new();
        };
        let base = inner
            .formatting
            .effective_extended_format(xf)
            .map_or(0, |xf| xf.font_index());
        crate::records::split_runs(&rich[pos].1, text, base, false).unwrap_or_default()
    }

    /// The workbook's number formats and XF table.
    ///
    /// # Errors
    ///
    /// Returns a source-change error when the source no longer matches.
    pub fn formatting(&self) -> Result<Arc<Formatting>> {
        self.metadata(|inner| Arc::clone(&inner.formatting))
    }

    /// The workbook's font table and color palette.
    ///
    /// # Errors
    ///
    /// Returns a source-change error, or a typed refusal when the open could
    /// not read the `Font` or `Palette` records under its leniency policy.
    pub fn style_tables(&self) -> Result<Arc<StyleTables>> {
        self.metadata(|inner| inner.styles.clone())?.ok_or_else(|| {
            SourceBackedError::InvalidData(
                "the workbook's Font or Palette records are not readable".into(),
            )
        })
    }

    /// Looks up one cell value by worksheet index and zero-based coordinates.
    pub fn cell_value_by_index(
        &self,
        worksheet_index: usize,
        row: u32,
        column: u32,
    ) -> Result<Option<litchi_core::sheet::CellValue>> {
        Ok(self
            .cell_by_index(worksheet_index, row, column)?
            .map(SourceBackedCell::into_value))
    }

    /// Looks up one cell by worksheet index with cooperative cancellation.
    pub fn cell_by_index_with_execution(
        &self,
        worksheet_index: usize,
        row: u32,
        column: u32,
        execution: &ExecutionContext,
    ) -> Result<Option<SourceBackedCell>> {
        execution.check().map_err(SourceBackedError::from)?;
        let worksheet = self
            .worksheet_by_index(worksheet_index)?
            .ok_or_else(|| SourceBackedError::WorksheetNotFound(worksheet_index.to_string()))?;
        worksheet.cell_with_execution(row, column, execution)
    }

    /// Looks up one cell value by worksheet index with cooperative
    /// cancellation.
    pub fn cell_value_by_index_with_execution(
        &self,
        worksheet_index: usize,
        row: u32,
        column: u32,
        execution: &ExecutionContext,
    ) -> Result<Option<litchi_core::sheet::CellValue>> {
        Ok(self
            .cell_by_index_with_execution(worksheet_index, row, column, execution)?
            .map(SourceBackedCell::into_value))
    }

    /// Alias for [`Self::cell_value_by_index`].
    pub fn cell_value(
        &self,
        worksheet_index: usize,
        row: u32,
        column: u32,
    ) -> Result<Option<litchi_core::sheet::CellValue>> {
        self.cell_value_by_index(worksheet_index, row, column)
    }

    /// Alias for [`Self::cell_value_by_index_with_execution`].
    pub fn cell_value_with_execution(
        &self,
        worksheet_index: usize,
        row: u32,
        column: u32,
        execution: &ExecutionContext,
    ) -> Result<Option<litchi_core::sheet::CellValue>> {
        self.cell_value_by_index_with_execution(worksheet_index, row, column, execution)
    }

    /// Looks up one cell by case-insensitive worksheet name and coordinates.
    pub fn cell_by_name(
        &self,
        name: &str,
        row: u32,
        column: u32,
    ) -> Result<Option<SourceBackedCell>> {
        let worksheet = self
            .worksheet_by_name(name)?
            .ok_or_else(|| SourceBackedError::WorksheetNotFound(name.to_string()))?;
        worksheet.cell(row, column)
    }

    /// Looks up one cell value by case-insensitive worksheet name.
    pub fn cell_value_by_name(
        &self,
        name: &str,
        row: u32,
        column: u32,
    ) -> Result<Option<litchi_core::sheet::CellValue>> {
        Ok(self
            .cell_by_name(name, row, column)?
            .map(SourceBackedCell::into_value))
    }

    /// Looks up one cell by worksheet name with cooperative cancellation.
    pub fn cell_by_name_with_execution(
        &self,
        name: &str,
        row: u32,
        column: u32,
        execution: &ExecutionContext,
    ) -> Result<Option<SourceBackedCell>> {
        execution.check().map_err(SourceBackedError::from)?;
        let worksheet = self
            .worksheet_by_name(name)?
            .ok_or_else(|| SourceBackedError::WorksheetNotFound(name.to_string()))?;
        worksheet.cell_with_execution(row, column, execution)
    }

    /// Looks up one cell value by worksheet name with cooperative
    /// cancellation.
    pub fn cell_value_by_name_with_execution(
        &self,
        name: &str,
        row: u32,
        column: u32,
        execution: &ExecutionContext,
    ) -> Result<Option<litchi_core::sheet::CellValue>> {
        Ok(self
            .cell_by_name_with_execution(name, row, column, execution)?
            .map(SourceBackedCell::into_value))
    }

    /// Returns the parsed workbook date system.
    pub fn date_system(&self) -> Result<DateSystem> {
        self.metadata(|inner| inner.formatting.date_system())
    }

    /// Returns the source version captured at open after a consistency check.
    pub fn source_version(&self) -> Result<SourceVersion> {
        if let Some(plan) = self.inner.pending.as_ref() {
            // A deferred owner still reads the original source through the
            // retained overlay plan. Fence that source before and after
            // asking the composed view for its version.
            self.ensure_current()?;
            let composed = plan.composed_source().map_err(deferred_overlay_error)?;
            let version = composed.version().map_err(SourceBackedError::Io);
            self.ensure_current()?;
            return version;
        }
        self.ensure_current()?;
        Ok(self.inner.expected_version)
    }

    /// Checks the original source retained by this owner for source-backed
    /// family commit paths. The deferred composed owner must not be used for
    /// this check: its source is the dynamic original that can change after
    /// the staged cell snapshot was captured.
    pub(crate) fn ensure_original_source_current(&self) -> crate::Result<()> {
        self.ensure_current()
            .map_err(crate::source_backed::workbook_error)
    }

    pub(crate) fn ensure_current(&self) -> std::result::Result<(), SourceBackedError> {
        self.inner.ensure_current()
    }

    pub(crate) fn needs_source_fence(&self) -> bool {
        self.inner.needs_source_fence()
    }

    /// Reads retained in-memory workbook metadata behind one trailing fence.
    ///
    /// `operation` reads only values this snapshot already owns; it consumes no
    /// source bytes. One observation after it therefore proves everything two
    /// observations around it proved, and it is the trailing one that bounds
    /// what the caller receives.
    fn metadata<T>(&self, operation: impl FnOnce(&SourceInner) -> T) -> Result<T> {
        let owner = self.effective_inner()?;
        let value = operation(&owner);
        self.finish_projection(&owner, Ok(value), false)
    }
}

fn allocate_materialization_buffer(length: usize, requested: u64) -> Result<Vec<u8>> {
    let mut bytes = Vec::new();
    bytes
        .try_reserve_exact(length)
        .map_err(|_error| SourceBackedError::Allocation {
            resource: "eager materialization buffer",
            requested,
        })?;
    bytes.resize(length, 0);
    Ok(bytes)
}

#[cfg(test)]
mod materialization_tests {
    use super::*;

    #[test]
    fn reserve_failure_is_reported_as_typed_allocation_error() {
        let error = allocate_materialization_buffer(usize::MAX, u64::MAX).unwrap_err();
        assert!(matches!(
            error,
            SourceBackedError::Allocation {
                resource: "eager materialization buffer",
                requested: u64::MAX,
            }
        ));
    }
}

impl SourceInner {
    fn clone_for_pending(&self, pending: Arc<ValidatedOverlayPlan>) -> Self {
        let tolerance = self
            .tolerance
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner())
            .clone();
        Self {
            source: Arc::clone(&self.source),
            cfb: Arc::clone(&self.cfb),
            expected_version: self.expected_version,
            source_fence: self.source_fence.clone(),
            workbook_path: Arc::clone(&self.workbook_path),
            workbook_stream_len: self.workbook_stream_len,
            sheets: Arc::clone(&self.sheets),
            worksheet_names: self.worksheet_names.clone(),
            sst: Arc::clone(&self.sst),
            formatting: Arc::clone(&self.formatting),
            settings: self.settings,
            styles: self.styles.clone(),
            encoding: self.encoding.clone(),
            limits: self.limits,
            leniency: self.leniency,
            external_link_limits: self.external_link_limits,
            query_cache: Arc::clone(&self.query_cache),
            tolerance: Mutex::new(tolerance),
            cursor_checks: Vec::new().into_boxed_slice(),
            pending: Some(pending),
            materialized: OnceLock::new(),
            deferred: true,
        }
    }

    fn clone_with_source_fence(&self, source_fence: Arc<SourceFence>) -> Self {
        let tolerance = self
            .tolerance
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner())
            .clone();
        Self {
            source: Arc::clone(&self.source),
            cfb: Arc::clone(&self.cfb),
            expected_version: self.expected_version,
            source_fence: Some(source_fence),
            workbook_path: Arc::clone(&self.workbook_path),
            workbook_stream_len: self.workbook_stream_len,
            sheets: Arc::clone(&self.sheets),
            worksheet_names: self.worksheet_names.clone(),
            sst: Arc::clone(&self.sst),
            formatting: Arc::clone(&self.formatting),
            settings: self.settings,
            styles: self.styles.clone(),
            encoding: self.encoding.clone(),
            limits: self.limits,
            leniency: self.leniency,
            external_link_limits: self.external_link_limits,
            query_cache: Arc::clone(&self.query_cache),
            tolerance: Mutex::new(tolerance),
            cursor_checks: Vec::new().into_boxed_slice(),
            pending: self.pending.clone(),
            materialized: OnceLock::new(),
            deferred: self.deferred,
        }
    }

    fn needs_source_fence(&self) -> bool {
        self.deferred || self.source_fence.is_some()
    }

    fn handoff_source_fence(&self) -> Option<Arc<SourceFence>> {
        self.source_fence.clone().or_else(|| {
            self.deferred.then(|| {
                Arc::new(SourceFence {
                    source: Arc::clone(&self.source),
                    cfb: Arc::clone(&self.cfb),
                    expected_version: self.expected_version,
                })
            })
        })
    }

    fn ensure_current(&self) -> Result<()> {
        if let Some(fence) = &self.source_fence {
            ensure_current_parts(&fence.source, &fence.cfb, fence.expected_version)?;
            // A composed target can observe an original-source mutation as an
            // I/O-shaped failure after the leading original check. Recheck
            // the retained source before returning that target error so the
            // handoff owner preserves the typed freshness contract; if the
            // original is still current, retain the target error boundary.
            return match ensure_current_parts(&self.source, &self.cfb, self.expected_version) {
                Ok(()) => Ok(()),
                Err(target_error) => {
                    match ensure_current_parts(&fence.source, &fence.cfb, fence.expected_version) {
                        Err(original_error) => Err(original_error),
                        Ok(()) => Err(target_error),
                    }
                },
            };
        }
        ensure_current_parts(&self.source, &self.cfb, self.expected_version)
    }
}

fn effective_inner(owner: &Arc<SourceInner>) -> Result<Arc<SourceInner>> {
    if !owner.deferred {
        return Ok(Arc::clone(owner));
    }
    // The cached target and the original parsed globals are both derived from
    // the source captured by this deferred owner. Check that dynamic source
    // before using either path so the first read cannot observe stale bytes.
    // The non-deferred path above intentionally keeps its existing fast path.
    owner.ensure_current()?;
    if let Some(materialized) = owner.materialized.get() {
        return Ok(Arc::clone(materialized));
    }
    let Some(plan) = owner.pending.as_ref().cloned() else {
        return Ok(Arc::clone(owner));
    };
    let target = (|| -> Result<Arc<SourceInner>> {
        let composed = plan.composed_source().map_err(deferred_overlay_error)?;
        let target = SourceBackedWorkbook::from_read_at_with_options(
            Arc::new(composed),
            SourceBackedOptions::new()
                .limits(owner.limits)
                .leniency(owner.leniency),
        )?;
        Ok(target.inner)
    })();
    // The composed reader reports an original-source mutation as I/O while
    // opening its target. Always run the original fence before propagating
    // that result so cold materialization has the same typed error promotion
    // as the cached projection path.
    owner.ensure_current()?;
    let target = target?;
    let _ = owner.materialized.set(Arc::clone(&target));
    Ok(owner.materialized.get().cloned().unwrap_or(target))
}

fn source_output_error(error: SourceBackedError) -> crate::source_backed::OutputError {
    crate::source_backed::OutputError::Package(crate::package::Error::Source(error))
}

fn deferred_overlay_error(error: litchi_cfb::OverlayError) -> SourceBackedError {
    match error {
        litchi_cfb::OverlayError::Ole(error) => SourceBackedError::from(error),
        litchi_cfb::OverlayError::Io(error)
        | litchi_cfb::OverlayError::Committed { source: error } => SourceBackedError::Io(error),
        litchi_cfb::OverlayError::SourceChanged { expected, observed } => {
            SourceBackedError::SourceChanged { expected, observed }
        },
        litchi_cfb::OverlayError::Allocation { resource, .. } => SourceBackedError::Allocation {
            resource,
            requested: u64::MAX,
        },
        litchi_cfb::OverlayError::IncompleteOutput { source, .. } => {
            deferred_overlay_error(*source)
        },
        litchi_cfb::OverlayError::Unavailable { reason } => SourceBackedError::InvalidData(reason),
        litchi_cfb::OverlayError::SourceFingerprintChanged { .. }
        | litchi_cfb::OverlayError::PreconditionFailed { .. }
        | litchi_cfb::OverlayError::TargetFingerprintChanged { .. } => {
            SourceBackedError::InvalidData("source-backed overlay identity changed".into())
        },
        _ => SourceBackedError::InvalidData("source-backed overlay failed".into()),
    }
}

/// Fences the retained source once for both the workbook snapshot and the CFB
/// view it was opened over.
///
/// `SourceInner` takes its source from `SharedOleFile::source_arc` and its
/// expected version from the same view, so the two expectations are the same
/// value observed against the same object. One observation therefore discharges
/// both, and `SharedOleFile::source_version` would only repeat it: nothing
/// between the observations reads a source byte. The debug assertion records
/// the identity this relies on.
fn ensure_current_parts(
    source: &Arc<dyn ReadAt>,
    cfb: &SharedOleFile,
    expected_version: SourceVersion,
) -> Result<()> {
    debug_assert_eq!(
        cfb.captured_source_version(),
        expected_version,
        "the workbook snapshot and its CFB view must share one captured source version"
    );
    let observed = source.version().map_err(SourceBackedError::Io)?;
    if observed != expected_version || cfb.captured_source_version() != expected_version {
        return Err(SourceBackedError::SourceChanged {
            expected: expected_version,
            observed,
        });
    }
    Ok(())
}

impl SourceBackedWorksheet {
    fn effective_owner(&self) -> Result<Arc<SourceInner>> {
        effective_inner(&self.owner)
    }

    /// Finish one projection operation with the owner that still observes the
    /// caller's dynamic source. A deferred or handed-off target is backed by
    /// a composed source whose version error is only an I/O-shaped projection
    /// of the original change; fence the original owner after the target
    /// operation so that a mutation in that window is promoted to typed
    /// `SourceChanged`.
    /// The fence runs before the operation result is returned, so freshness
    /// keeps the same precedence as the workbook-level projection fences.
    fn finish_projection<T>(&self, result: Result<T>) -> Result<T> {
        if self.owner.needs_source_fence() {
            self.owner.ensure_current()?;
        }
        result
    }

    /// Zero-based worksheet index.
    pub fn index(&self) -> Result<usize> {
        self.metadata(|sheet| sheet.worksheet_index.unwrap_or_default())
    }

    /// Worksheet name.
    pub fn name(&self) -> Result<String> {
        self.metadata(|sheet| sheet.name.clone())
    }

    /// Workbook-tab index.
    pub fn workbook_index(&self) -> Result<usize> {
        self.metadata(|sheet| sheet.workbook_index)
    }

    /// Sheet visibility.
    pub fn visibility(&self) -> Result<SheetVisibility> {
        self.metadata(|sheet| sheet.visibility)
    }

    /// Sheet kind.
    pub fn kind(&self) -> Result<SheetKind> {
        self.metadata(|sheet| sheet.kind)
    }

    /// Worksheet metadata descriptor without source offsets.
    pub fn descriptor(&self) -> Result<SourceBackedWorksheetDescriptor> {
        self.metadata(descriptor)
    }

    /// Reads one cell by zero-based row and column.
    pub fn cell(&self, row: u32, column: u32) -> Result<Option<SourceBackedCell>> {
        let owner = self.effective_owner()?;
        let result = query_cell(&owner, self.sheet_index, row, column, None);
        self.finish_projection(result)
    }

    /// Reads one cell by zero-based row and column with cooperative
    /// cancellation.
    pub fn cell_with_execution(
        &self,
        row: u32,
        column: u32,
        execution: &ExecutionContext,
    ) -> Result<Option<SourceBackedCell>> {
        let owner = self.effective_owner()?;
        let result = query_cell(&owner, self.sheet_index, row, column, Some(execution));
        self.finish_projection(result)
    }

    /// Reads one cell value by zero-based row and column.
    pub fn cell_value(
        &self,
        row: u32,
        column: u32,
    ) -> Result<Option<litchi_core::sheet::CellValue>> {
        Ok(self.cell(row, column)?.map(SourceBackedCell::into_value))
    }

    /// Reads one cell value by zero-based row and column with cooperative
    /// cancellation.
    pub fn cell_value_with_execution(
        &self,
        row: u32,
        column: u32,
        execution: &ExecutionContext,
    ) -> Result<Option<litchi_core::sheet::CellValue>> {
        Ok(self
            .cell_with_execution(row, column, execution)?
            .map(SourceBackedCell::into_value))
    }

    /// Reports every stored cell of this worksheet, in stream order, from
    /// **one** validated scan.
    ///
    /// [`cell`](Self::cell) scans the whole worksheet substream to its EOF for
    /// every lookup, so reading a worksheet cell by cell costs one full
    /// validated scan per cell. This walks the same records once, under the
    /// same limits, taking the same checks in the same order, and hands each
    /// stored cell to `visitor`.
    ///
    /// The scan always runs to the worksheet's EOF: the visitor cannot stop it
    /// early, so a malformed record beyond the last cell is refused here
    /// exactly as [`cell`](Self::cell) refuses it. A visitor that returns an
    /// error does end the scan, and that error is returned unchanged.
    ///
    /// A cell is *stored* when the worksheet holds a record for it; blank and
    /// unformatted-blank records are reported, positions with no record are
    /// not, and a worksheet that stores the same position twice reports it
    /// twice, in the order the records appear. Nothing is retained between
    /// calls, so two calls cost two scans.
    ///
    /// # Errors
    ///
    /// Returns the same framing, limit, parse and freshness errors as
    /// [`cell`](Self::cell), or whatever `visitor` returns.
    pub fn visit_cells<F>(&self, visitor: F) -> Result<()>
    where
        F: FnMut(SourceBackedCell) -> Result<()>,
    {
        let owner = self.effective_owner()?;
        let result =
            visit_worksheet_cells(&owner, self.sheet_index, None, Default::default(), visitor);
        self.finish_projection(result)
    }

    /// Reports the same cells as [`visit_cells`](Self::visit_cells) for a
    /// caller that uses their values but not the text of their formulas.
    ///
    /// [`SourceBackedCell::formula`] is unchanged.
    /// [`SourceBackedCell::display_formula`] keeps the redundant parentheses
    /// of the native spelling, which saves building a second text for every
    /// formula.
    ///
    /// # Errors
    ///
    /// As [`visit_cells`](Self::visit_cells).
    pub fn visit_cell_values<F>(&self, visitor: F) -> Result<()>
    where
        F: FnMut(SourceBackedCell) -> Result<()>,
    {
        let owner = self.effective_owner()?;
        let result = visit_worksheet_cells(
            &owner,
            self.sheet_index,
            None,
            crate::formula::StreamRenderer::native_only(),
            visitor,
        );
        self.finish_projection(result)
    }

    /// Reports every stored cell of this worksheet from one validated scan,
    /// with cooperative cancellation.
    ///
    /// See [`visit_cells`](Self::visit_cells); this variant checks `execution`
    /// at every point the selected-cell query checks it.
    ///
    /// # Errors
    ///
    /// As [`visit_cells`](Self::visit_cells), plus cancellation.
    pub fn visit_cells_with_execution<F>(
        &self,
        execution: &ExecutionContext,
        visitor: F,
    ) -> Result<()>
    where
        F: FnMut(SourceBackedCell) -> Result<()>,
    {
        let owner = self.effective_owner()?;
        let result = visit_worksheet_cells(
            &owner,
            self.sheet_index,
            Some(execution),
            Default::default(),
            visitor,
        );
        self.finish_projection(result)
    }

    /// Reads one retained worksheet descriptor behind one trailing fence.
    ///
    /// The lookup and `operation` read only retained in-memory state, so they
    /// consume no source bytes and the trailing observation proves what the
    /// leading and trailing pair proved. The missing-worksheet branch fences
    /// before reporting so a changed source still takes precedence over
    /// `WorksheetNotFound`, which is the order the leading fence produced.
    fn metadata<T>(&self, operation: impl FnOnce(&SheetEntry) -> T) -> Result<T> {
        let owner = self.effective_owner()?;
        let Some(sheet) = owner.sheets.get(self.sheet_index) else {
            let result = Err(SourceBackedError::WorksheetNotFound(
                self.sheet_index.to_string(),
            ));
            if !self.owner.needs_source_fence() {
                owner.ensure_current()?;
            }
            return self.finish_projection(result);
        };
        let value = operation(sheet);
        if !self.owner.needs_source_fence() {
            owner.ensure_current()?;
        }
        self.finish_projection(Ok(value))
    }
}

mod cell_links;
mod cursor;
mod settings;
pub use cursor::CellCursor;

struct ParsedGlobals {
    global_end: u64,
    sheets: Vec<SheetEntry>,
    sst: SharedStringSstScan,
    formatting: Formatting,
    settings: settings::Globals,
    styles: Option<StyleTables>,
    encoding: Encoding,
    tolerance: ToleranceReport,
}

/// The workbook's font table and color palette, for cell formatting reads.
#[derive(Debug, Clone, Default)]
pub struct StyleTables {
    fonts: Vec<crate::font::Font>,
    palette: crate::Palette,
}

impl StyleTables {
    /// Fonts in record order.
    #[must_use]
    pub fn fonts(&self) -> &[crate::font::Font] {
        &self.fonts
    }

    /// The font an XF's logical font index names.
    #[must_use]
    pub fn font(&self, index: u16) -> Option<&crate::font::Font> {
        self.fonts.iter().find(|font| font.index() == index)
    }

    /// The workbook color palette.
    #[must_use]
    pub const fn palette(&self) -> &crate::Palette {
        &self.palette
    }

    /// Parse `Font` and `Palette` records from the globals the open already
    /// read. The scratch tolerance log keeps the open's own repair report and
    /// refusal behavior unchanged; a table this parse cannot read is reported
    /// when a caller asks for it.
    fn parse(records: &[RecordRef<'_>], leniency: Leniency) -> Option<Self> {
        let mut tolerance = ToleranceLog::new(leniency);
        let mut fonts = Vec::new();
        let mut palette = crate::Palette::default();
        let mut palette_seen = 0_u32;
        for record in records {
            match record.kind().get() {
                crate::font::FONT_RECORD_TYPE => {
                    let index = crate::font::logical_font_index(fonts.len()).ok()?;
                    fonts.push(
                        crate::font::Font::parse_record(index, record.payload(), &mut tolerance)
                            .ok()?,
                    );
                },
                0x0092 => {
                    palette = crate::Palette::parse_unique_record(
                        record.payload(),
                        u32::try_from(record.offset()).unwrap_or(u32::MAX),
                        &mut palette_seen,
                        tolerance.report_mut(),
                    )
                    .ok()?;
                },
                _ => {},
            }
        }
        Some(Self { fonts, palette })
    }
}

fn descriptor(sheet: &SheetEntry) -> SourceBackedWorksheetDescriptor {
    SourceBackedWorksheetDescriptor {
        index: sheet.worksheet_index.unwrap_or_default(),
        workbook_index: sheet.workbook_index,
        name: sheet.name.clone(),
        visibility: sheet.visibility,
        kind: sheet.kind,
    }
}

fn descriptors(sheets: &[SheetEntry]) -> Vec<SourceBackedWorksheetDescriptor> {
    sheets
        .iter()
        .filter(|sheet| sheet.worksheet_index.is_some())
        .map(descriptor)
        .collect()
}

fn select_workbook_stream(
    cfb: &SharedOleFile,
    source: &Arc<dyn ReadAt>,
    expected_version: SourceVersion,
) -> Result<(Vec<String>, u64)> {
    // `SharedOleFile::stream_len` resolves a name against the directory tree
    // captured and validated while opening; it consumes no source byte. A
    // leading fence here would therefore prove exactly what the fence on each
    // of the four exits proves, and those exits are where it matters: every
    // one of them observes before it reports, so a changed source still
    // outranks `WorkbookStreamMissing` and the mapped CFB error. This is the
    // shape of the retained-metadata helpers -- fence once, after the value
    // is produced.
    for name in ["Workbook", "Book"] {
        let path = vec![name.to_string()];
        let refs = [name];
        match cfb.stream_len(&refs) {
            Ok(length) => {
                ensure_current_parts(source, cfb, expected_version)?;
                return Ok((path, length));
            },
            Err(OleError::StreamNotFound) => {
                ensure_current_parts(source, cfb, expected_version)?;
            },
            Err(error) => {
                ensure_current_parts(source, cfb, expected_version)?;
                return Err(SourceBackedError::from(error));
            },
        }
    }
    ensure_current_parts(source, cfb, expected_version)?;
    Err(SourceBackedError::WorkbookStreamMissing)
}

/// Retained buffer for one workbook-globals scan.
///
/// The buffer holds Workbook stream bytes `[0, filled)` and is grown only by
/// reads that start at `filled`, so a byte is read from the source at most
/// once. Each fill issues one physical read per contiguous FAT run and takes
/// one source-version observation.
///
/// The allocation-chain position is retained across fills in a
/// [`StreamChainHint`]. `read_stream_range` walks the FAT from the stream's
/// **first** sector on every call, so a scan that fills forward in `n` windows
/// walks the prefix `n` times; one hint walks each chain link once for the
/// whole scan. The hint is three integers and a stream identity — it is not an
/// index of the chain — so retaining it allocates nothing and costs no memory
/// proportional to the stream. Everything else about the read, including which
/// physical runs it issues and where it fences the retained source, is
/// unchanged: `read_stream_range` is the same function with a fresh hint.
struct GlobalsBuffer<'a> {
    cfb: &'a SharedOleFile,
    refs: &'a [&'a str],
    stream_len: u64,
    max_global_bytes: u64,
    bytes: Vec<u8>,
    filled: u64,
    /// Allocation-chain position for the next fill. Empty before the first
    /// fill; a hint that does not apply to a fill is ignored by the reader.
    chain: StreamChainHint<'a>,
    /// Size of the next window fill, before clamping.
    window: u64,
    /// Smallest `lbPlyPos` seen in a `BoundSheet8` payload framed *so far*.
    min_sheet_start: Option<u64>,
    /// Cleared permanently once framing contradicts `min_sheet_start`.
    sheet_clamp_active: bool,
}

impl<'a> GlobalsBuffer<'a> {
    fn new(
        cfb: &'a SharedOleFile,
        refs: &'a [&'a str],
        stream_len: u64,
        max_global_bytes: u64,
    ) -> Self {
        Self {
            cfb,
            refs,
            stream_len,
            max_global_bytes,
            bytes: Vec::new(),
            filled: 0,
            chain: cfb.chain_hint(),
            window: GLOBALS_FIRST_WINDOW_BYTES,
            min_sheet_start: None,
            sheet_clamp_active: true,
        }
    }

    /// Upper bound for one window fill. Never below `need`: every check that
    /// gates `need` has already run against header bytes resident in the
    /// buffer, so a fill that stopped short of `need` would not advance and
    /// the scan would not terminate.
    fn fill_cap(&mut self, need: u64) -> u64 {
        if self.sheet_clamp_active
            && self
                .min_sheet_start
                .is_some_and(|sheet_start| need > sheet_start)
        {
            // Globals frame past the smallest declared sheet position, so
            // `lbPlyPos` is corrupt. Drop the clamp for the rest of the scan
            // rather than re-deriving it; `validate_sheet_offsets` still
            // reports the inconsistency with its own error.
            self.sheet_clamp_active = false;
        }
        // `max_global_bytes` bounds retained globals, not the four header
        // bytes that prove a record crosses it: today's order reads that
        // header and then reports "global bytes" with the record's real end.
        let mut cap = self.stream_len.min(self.max_global_bytes.max(need));
        if self.sheet_clamp_active {
            if let Some(sheet_start) = self.min_sheet_start {
                cap = cap.min(sheet_start);
            }
        }
        cap.max(need)
    }

    /// Ensures stream bytes `[0, need)` are resident.
    ///
    /// `exact` reads only the missing bytes; otherwise the fill extends to the
    /// current window, clamped by the stream length, by `max_global_bytes` and
    /// by the smallest known `BoundSheet8` position.
    fn ensure(&mut self, need: u64, exact: bool) -> Result<()> {
        if need <= self.filled {
            return Ok(());
        }
        if need > self.stream_len {
            // Unreachable: `header_end > stream_len` and `end > stream_len`
            // are both rejected before the bytes are requested. Reported as
            // data rather than asserted so a future caller cannot panic here.
            return Err(SourceBackedError::InvalidData(
                "BIFF global fill exceeds the Workbook stream".into(),
            ));
        }
        let end = if exact {
            need
        } else {
            let cap = self.fill_cap(need);
            let end = need.max(self.filled.saturating_add(self.window)).min(cap);
            self.window = self.window.saturating_mul(2).min(GLOBALS_MAX_WINDOW_BYTES);
            end
        };
        let start =
            usize::try_from(self.filled).map_err(|_error| SourceBackedError::ResourceLimit {
                resource: "global address space",
                observed: self.filled,
                maximum: usize::MAX as u64,
            })?;
        let finish = usize::try_from(end).map_err(|_error| SourceBackedError::ResourceLimit {
            resource: "global address space",
            observed: end,
            maximum: usize::MAX as u64,
        })?;
        self.bytes
            .try_reserve_exact(finish - start)
            .map_err(|_error| SourceBackedError::Allocation {
                resource: "workbook globals buffer",
                requested: finish as u64,
            })?;
        self.bytes.resize(finish, 0);
        let cfb: &'a SharedOleFile = self.cfb;
        cfb.read_stream_range_hinted(
            self.refs,
            self.filled,
            &mut self.bytes[start..finish],
            &mut self.chain,
        )
        .map_err(SourceBackedError::from)?;
        self.filled = end;
        Ok(())
    }

    /// Folds one framed `BoundSheet8` stream position into the fill clamp.
    ///
    /// Sheet substreams start at or after the globals end, so no globals byte
    /// lives at or after the smallest position. The clamp is the minimum over
    /// the `BoundSheet8` records framed so far, not over the whole globals:
    /// [MS-XLS] 2.4.28 imposes no ordering on `lbPlyPos`, so a later record may
    /// lower it, and fills issued before that record saw only the higher
    /// bound. A running minimum is still a correct bound on each fill at the
    /// time it is issued, and establishing the true minimum first would need a
    /// second pass over the globals. The value only ever lowers the clamp, so
    /// it cannot invalidate bytes already read; a position at or below `filled`
    /// instead disables the clamp at the next fill, because read bytes cannot
    /// be unread. Malformed payloads raise no error here: the semantic pass
    /// below keeps the existing error order.
    fn note_sheet_start(&mut self, position: u64) {
        self.min_sheet_start = Some(match self.min_sheet_start {
            Some(current) => current.min(position),
            None => position,
        });
    }

    fn header(&self, offset: usize) -> [u8; 4] {
        [
            self.bytes[offset],
            self.bytes[offset + 1],
            self.bytes[offset + 2],
            self.bytes[offset + 3],
        ]
    }
}

/// Refuse a workbook whose external-link records (`SupBook`, `ExternName`,
/// `XCT`, `CRN`, [MS-XLS] 2.4.271, 2.4.105, 2.4.352, 2.4.65) exceed
/// `limits`, as an eager open of the same bytes does when the records are
/// well formed.
///
/// The scan runs the eager reader's collector over the framed globals but
/// keeps no cached cell row, so it counts the cached values without
/// retaining them. A record the eager reader refuses as malformed ends the
/// scan without an error: this owner does not build the external-link
/// model, and a bound the eager reader would apply only after that record is
/// never reached there either. On such input the first error differs from
/// an eager open's: the eager open reports the malformed record, and here it
/// surfaces only when a read first loads the eager workbook.
fn check_external_link_limits(
    records: &[RecordRef<'_>],
    limits: crate::ExternalLinkLimits,
) -> Result<()> {
    let mut collector = crate::external_link::ExternalLinkCollector::limit_scan(limits);
    for record in records {
        match collector.feed_record(record.kind().get(), record.payload()) {
            Ok(()) => {},
            Err(
                error @ Error::Limit {
                    kind: crate::error::LimitKind::ExternalLink(_),
                    ..
                },
            ) => return Err(SourceBackedError::Parse(error)),
            Err(_) => return Ok(()),
        }
    }
    Ok(())
}

fn parse_globals(
    cfb: &SharedOleFile,
    path: &[String],
    stream_len: u64,
    limits: SourceBackedLimits,
    leniency: Leniency,
    external_link_limits: crate::ExternalLinkLimits,
) -> Result<ParsedGlobals> {
    let refs = path.iter().map(String::as_str).collect::<Vec<_>>();
    let mut offset = 0_u64;
    let mut record_count = 0_usize;
    let mut globals = GlobalsBuffer::new(cfb, &refs, stream_len, limits.max_global_bytes);

    // One pass frames the globals and retains the bytes the semantic pass
    // below reads, so no globals byte is read from the source twice.
    //
    // The first `GLOBALS_EXACT_PROLOGUE_RECORDS` records are read exactly.
    // [MS-XLS] 2.1.7.20.1 defines the globals substream as
    // `GLOBALS = BOF [WriteProtect] [FilePass] [Template] ...`, so a FilePass
    // record occupies one of the first three positions and an encrypted
    // workbook is refused with no byte of its payload read. The guarantee
    // actually extends one record further: the last prologue record's fetch
    // buffers the header of record four as well, and `ensure` is a no-op for a
    // header already resident, so a FilePass at index four is also refused
    // before any fill is issued. A FilePass framed later may have payload
    // bytes resident in a fill buffer; they are never framed, interpreted or
    // published, and the refusal is unchanged.
    //
    // From the fifth record on, a fill covers records `i..i+k` before the
    // checks of records `i+1..i+k` run, so a source that fails at a later
    // offset reports its I/O or `SourceChanged` error before a FilePass or
    // limit error of an intermediate record. The prologue couples reads the
    // same way over one record: it fetches record `i`'s payload together with
    // record `i + 1`'s four-byte header, so a source error located in either
    // surfaces during record `i`'s iteration. The per-record check order is
    // unchanged in both phases; only the read coupling is new.
    loop {
        let exact = record_count < GLOBALS_EXACT_PROLOGUE_RECORDS;
        let header_end = offset.checked_add(4).ok_or_else(|| {
            SourceBackedError::InvalidData("BIFF global header offset overflows".into())
        })?;
        if header_end > stream_len {
            return Err(SourceBackedError::InvalidData(
                "truncated BIFF global record header".into(),
            ));
        }
        globals.ensure(header_end, exact)?;
        let header = globals.header(offset as usize);
        let kind = u16::from_le_bytes([header[0], header[1]]);
        if kind == FILEPASS {
            return Err(SourceBackedError::EncryptedUnsupported);
        }
        let payload_len = usize::from(u16::from_le_bytes([header[2], header[3]]));
        if payload_len > litchi_biff::MAX_RECORD_BYTES {
            return Err(SourceBackedError::ResourceLimit {
                resource: "BIFF record bytes",
                observed: payload_len as u64,
                maximum: litchi_biff::MAX_RECORD_BYTES as u64,
            });
        }
        let frame_len = 4_u64
            .checked_add(payload_len as u64)
            .ok_or_else(|| SourceBackedError::InvalidData("BIFF global frame overflows".into()))?;
        let end = offset
            .checked_add(frame_len)
            .ok_or_else(|| SourceBackedError::InvalidData("BIFF global offset overflows".into()))?;
        if end > stream_len {
            return Err(SourceBackedError::InvalidData(
                "BIFF global record exceeds Workbook stream".into(),
            ));
        }
        let Some(next_count) = record_count.checked_add(1) else {
            return Err(SourceBackedError::ResourceLimit {
                resource: "global records",
                observed: u64::MAX,
                maximum: limits.max_global_records as u64,
            });
        };
        record_count = next_count;
        if record_count > limits.max_global_records {
            return Err(SourceBackedError::ResourceLimit {
                resource: "global records",
                observed: record_count as u64,
                maximum: limits.max_global_records as u64,
            });
        }
        if end > limits.max_global_bytes {
            return Err(SourceBackedError::ResourceLimit {
                resource: "global bytes",
                observed: end,
                maximum: limits.max_global_bytes,
            });
        }
        // In the exact prologue the payload fetch also covers the next record's
        // four-byte header, so a prologue record costs one read rather than
        // two. The next header is framed at the top of the following
        // iteration, where a FilePass is refused before any ensure for its own
        // payload runs, so no FilePass payload byte is ever requested. The
        // extra four bytes are clamped only by the stream length: today's
        // order also reads a record's header before checking that record
        // against `max_global_bytes`. EOF takes no prefetch, so the prologue
        // never reads past the globals end.
        let need = if exact && kind != EOF {
            end.saturating_add(4).min(stream_len)
        } else {
            end
        };
        globals.ensure(need, exact)?;
        if kind == BOUND_SHEET && payload_len >= 4 {
            let payload = header_end as usize;
            globals.note_sheet_start(u64::from(u32::from_le_bytes([
                globals.bytes[payload],
                globals.bytes[payload + 1],
                globals.bytes[payload + 2],
                globals.bytes[payload + 3],
            ])));
        }
        offset = end;
        if kind == EOF {
            if payload_len != 0 {
                return Err(SourceBackedError::InvalidData(
                    "Workbook globals EOF has a non-empty payload".into(),
                ));
            }
            break;
        }
    }

    let global_len =
        usize::try_from(offset).map_err(|_error| SourceBackedError::ResourceLimit {
            resource: "global address space",
            observed: offset,
            maximum: usize::MAX as u64,
        })?;
    // A window fill may reach past the globals end, never past the stream
    // length, `max_global_bytes` or the smallest known sheet position. Those
    // bytes are dropped here and are never framed or interpreted.
    let mut bytes = globals.bytes;
    bytes.truncate(global_len);

    let biff_limits = BiffLimits {
        max_records: limits.max_global_records,
        max_record_bytes: litchi_biff::MAX_RECORD_BYTES,
        max_input_bytes: usize::try_from(limits.max_global_bytes).unwrap_or(usize::MAX),
        max_output_bytes: usize::MAX,
    };
    let mut records = Vec::new();
    records
        .try_reserve(record_count)
        .map_err(|_error| SourceBackedError::Allocation {
            resource: "global records",
            requested: record_count as u64,
        })?;
    for record in BiffRecords::new(&bytes, biff_limits).map_err(map_biff_error)? {
        records.push(record.map_err(map_biff_error)?);
    }
    let first = records
        .first()
        .ok_or_else(|| SourceBackedError::InvalidData("Workbook globals are empty".into()))?;
    if first.kind().get() != BOF {
        return Err(SourceBackedError::InvalidData(
            "Workbook globals do not start with BOF".into(),
        ));
    }
    let bof = BofRecord::parse(first.payload()).map_err(SourceBackedError::Parse)?;
    if bof.version as u16 != BIFF8 {
        return Err(SourceBackedError::UnsupportedBiffVersion(
            bof.version as u16,
        ));
    }
    if first.payload().len() < 4 {
        return Err(SourceBackedError::Parse(Error::InvalidLength {
            expected: 4,
            found: first.payload().len(),
        }));
    }
    let substream_type = bof.substream_type;
    if substream_type != WORKBOOK_BOF_TYPE {
        return Err(SourceBackedError::InvalidData(
            "Workbook globals BOF has an invalid substream type".into(),
        ));
    }
    let Some(last) = records.last() else {
        return Err(SourceBackedError::InvalidData(
            "Workbook globals do not end with EOF".into(),
        ));
    };
    if last.kind().get() != EOF {
        return Err(SourceBackedError::InvalidData(
            "Workbook globals do not end with EOF".into(),
        ));
    }
    if !last.payload().is_empty() {
        return Err(SourceBackedError::InvalidData(
            "Workbook globals EOF has a non-empty payload".into(),
        ));
    }

    let mut tolerance = ToleranceLog::new(leniency);
    let mut encoding =
        Encoding::from_codepage(DEFAULT_CODEPAGE).map_err(SourceBackedError::Parse)?;
    // BoundSheet8 names use the workbook CODEPAGE.  Keep the raw payloads
    // until all globals have been framed so a late CODEPAGE has the same
    // semantics as the eager parser.
    let mut settings = settings::Globals::default();
    let mut bound_payloads = Vec::<&[u8]>::new();
    let mut sst_refs = Vec::<RecordRef<'_>>::new();
    let mut sst_seen = false;
    let mut i = 0_usize;
    while i < records.len() {
        let record = records[i];
        match record.kind().get() {
            FILEPASS => return Err(SourceBackedError::EncryptedUnsupported),
            CODEPAGE => {
                if record.payload().len() != 2 {
                    return Err(SourceBackedError::Parse(Error::InvalidLength {
                        expected: 2,
                        found: record.payload().len(),
                    }));
                }
                let codepage = u16::from_le_bytes([record.payload()[0], record.payload()[1]]);
                let (selected, fell_back) = Encoding::from_codepage_or_fallback(codepage);
                if fell_back {
                    tolerance.report_mut().record(
                        EncodingDefect::UnsupportedCodePage,
                        u32::try_from(record.offset()).unwrap_or(u32::MAX),
                        u32::from(codepage),
                    );
                }
                encoding = selected;
            },
            BOUND_SHEET => {
                if bound_payloads.len() >= limits.max_sheet_count {
                    return Err(SourceBackedError::ResourceLimit {
                        resource: "sheet count",
                        observed: (bound_payloads.len() + 1) as u64,
                        maximum: limits.max_sheet_count as u64,
                    });
                }
                bound_payloads
                    .try_reserve(1)
                    .map_err(|_error| SourceBackedError::Allocation {
                        resource: "BoundSheet8 payloads",
                        requested: 1,
                    })?;
                bound_payloads.push(record.payload());
            },
            SST => {
                if sst_seen {
                    return Err(SourceBackedError::InvalidData(
                        "Workbook globals contain multiple SST records".into(),
                    ));
                }
                sst_seen = true;
                sst_refs
                    .try_reserve(1)
                    .map_err(|_error| SourceBackedError::Allocation {
                        resource: "SST record references",
                        requested: 1,
                    })?;
                sst_refs.push(record);
                while records
                    .get(i + 1)
                    .is_some_and(|next| next.kind().get() == CONTINUE)
                {
                    i += 1;
                    sst_refs
                        .try_reserve(1)
                        .map_err(|_error| SourceBackedError::Allocation {
                            resource: "SST record references",
                            requested: 1,
                        })?;
                    sst_refs.push(records[i]);
                }
                if record.payload().len() < 8 {
                    return Err(SourceBackedError::Parse(Error::InvalidLength {
                        expected: 8,
                        found: record.payload().len(),
                    }));
                }
                let total = u32::from_le_bytes([
                    record.payload()[0],
                    record.payload()[1],
                    record.payload()[2],
                    record.payload()[3],
                ]);
                let unique = u32::from_le_bytes([
                    record.payload()[4],
                    record.payload()[5],
                    record.payload()[6],
                    record.payload()[7],
                ]);
                let maximum = limits.max_sst_entries as u64;
                if u64::from(total) > maximum || u64::from(unique) > maximum {
                    return Err(SourceBackedError::ResourceLimit {
                        resource: "SST entries",
                        observed: u64::from(total.max(unique)),
                        maximum,
                    });
                }
            },
            _ => settings.observe(record, records.get(i + 1)),
        }
        i += 1;
    }
    if bound_payloads.is_empty() {
        return Err(SourceBackedError::InvalidData(
            "Workbook globals contain no BoundSheet8 records".into(),
        ));
    }
    let mut bounds = Vec::new();
    bounds
        .try_reserve(bound_payloads.len())
        .map_err(|_error| SourceBackedError::Allocation {
            resource: "BoundSheet8 records",
            requested: bound_payloads.len() as u64,
        })?;
    for (sheet_index, payload) in (0_u32..).zip(bound_payloads) {
        bounds.push(
            BoundSheetRecord::parse_checked(payload, &encoding, sheet_index, &mut tolerance)
                .map_err(SourceBackedError::Parse)?,
        );
    }
    crate::records::check_duplicate_sheet_names(
        bounds.iter().map(|bound| bound.name.as_str()),
        &mut tolerance,
    )
    .map_err(|error| match error {
        Error::Allocation(_) => SourceBackedError::Allocation {
            resource: "BoundSheet8 names",
            requested: bounds.len() as u64,
        },
        error => SourceBackedError::Parse(error),
    })?;
    let formatting =
        Formatting::parse_globals(&records, &mut tolerance).map_err(SourceBackedError::Parse)?;
    let styles = StyleTables::parse(&records, leniency);
    let sst = scan_shared_string_records(&sst_refs, tolerance.report_mut())
        .map_err(map_shared_string_error)?;
    check_external_link_limits(&records, external_link_limits)?;

    let mut sheets = Vec::new();
    sheets
        .try_reserve(bounds.len())
        .map_err(|_error| SourceBackedError::Allocation {
            resource: "source-backed sheet descriptors",
            requested: bounds.len() as u64,
        })?;
    let mut worksheet_index = 0_usize;
    for (workbook_index, sheet) in bounds.into_iter().enumerate() {
        let (visibility, kind) = (
            match sheet.visible {
                crate::records::SheetVisible::Visible => SheetVisibility::Visible,
                crate::records::SheetVisible::Hidden => SheetVisibility::Hidden,
                crate::records::SheetVisible::VeryHidden => SheetVisibility::VeryHidden,
            },
            match sheet.sheet_type {
                SheetType::WorkSheet => SheetKind::WorksheetOrDialog,
                SheetType::MacroSheet => SheetKind::MacroSheet,
                SheetType::ChartSheet => SheetKind::ChartSheet,
                SheetType::VBModule => SheetKind::VbaModule,
            },
        );
        let current_worksheet_index = (kind == SheetKind::WorksheetOrDialog).then(|| {
            let value = worksheet_index;
            worksheet_index += 1;
            value
        });
        sheets.push(SheetEntry {
            workbook_index,
            worksheet_index: current_worksheet_index,
            name: sheet.name,
            visibility,
            kind,
            start: u64::from(sheet.position),
            end: stream_len,
            link_span: OnceLock::new(),
            has_tables: OnceLock::new(),
        });
    }
    Ok(ParsedGlobals {
        settings,
        global_end: offset,
        sheets,
        sst,
        formatting,
        styles,
        encoding,
        tolerance: tolerance.into_report(),
    })
}

fn validate_sheet_offsets(
    stream_len: u64,
    global_end: u64,
    sheets: &mut [SheetEntry],
) -> Result<()> {
    let mut order = (0..sheets.len()).collect::<Vec<_>>();
    order.sort_unstable_by_key(|index| sheets[*index].start);
    for pair in order.windows(2) {
        if sheets[pair[0]].start == sheets[pair[1]].start {
            return Err(SourceBackedError::InvalidData(
                "duplicate BoundSheet8 stream offsets".into(),
            ));
        }
    }
    for (position, index) in order.iter().copied().enumerate() {
        let start = sheets[index].start;
        let upper_bound = order
            .get(position + 1)
            .map_or(stream_len, |next| sheets[*next].start);
        if start < global_end
            || start >= upper_bound
            || start.checked_add(4).is_none_or(|value| value > upper_bound)
            || upper_bound > stream_len
        {
            return Err(SourceBackedError::InvalidData(
                "BoundSheet8 stream offset is outside the Workbook stream".into(),
            ));
        }
        sheets[index].end = upper_bound;
    }
    Ok(())
}

struct WorksheetFrame {
    kind: u16,
    payload_len: usize,
}

/// Windowed reader over one worksheet substream.
///
/// The scan keeps stream bytes `[window_start, window_start + window.len())`
/// resident and holds the cursor at the end of that range, so one fill serves
/// the headers and payloads of the records it covers. Every fill is clamped by
/// `fill_bound`, which is the selected sheet's own validated end lowered by
/// `max_worksheet_scan_bytes` measured from the sheet start, and fills start at
/// `window_start + window.len()` and move forward only, so a byte is read from
/// the source at most once. A skipped payload that ends past the filled end is
/// passed with `skip_forward`, which reads nothing.
///
/// The cursor is retained rather than replaced by `read_stream_range`: a
/// worksheet substream starts deep in the Workbook stream, and the cursor keeps
/// its allocation-chain position across fills instead of walking the chain from
/// the first sector on every call.
struct WorksheetScan<'a> {
    cursor: SharedOleStreamCursor<'a>,
    upper_bound: u64,
    /// Highest stream offset any fill may reach.
    fill_bound: u64,
    /// Stream offset of the next byte the scan consumes.
    position: u64,
    /// Stream offset of `window[0]`.
    window_start: u64,
    window: Vec<u8>,
    /// Size of the next window fill, before clamping.
    target: u64,
    scanned_bytes: u64,
    scanned_records: usize,
    limits: SourceBackedLimits,
    execution: Option<&'a ExecutionContext>,
    /// Recycled buffer for payloads a caller keeps across later frames.
    scratch: Vec<u8>,
}

impl<'a> WorksheetScan<'a> {
    /// Opens a scan at `start`, resuming the allocation-chain walk from `chain`.
    ///
    /// `stream_cursor_at` reaches `start` by walking the workbook stream's
    /// allocation chain from its **first** sector, every time: that was
    /// measured at 28,143 links over a 16-sheet workbook's text extraction,
    /// about 91% of them re-walks of a prefix an earlier sheet had already
    /// walked. `chain` keeps that position open. A document-wide operation
    /// passes one for all of its sheets; a single-sheet operation passes a
    /// fresh one, which is exactly `stream_cursor_at`.
    ///
    /// It is deliberately **not** the shared-string resolver's hint. A hint
    /// retains one position and is discarded when it sits past the offset
    /// asked for, so a single hint alternating between the string table and a
    /// worksheet region would be discarded on every resolve and again on every
    /// sheet, saving nothing on either. The two lifetimes are disjoint for that
    /// reason.
    fn new(
        cfb: &'a SharedOleFile,
        path: &'a [&'a str],
        start: u64,
        upper_bound: u64,
        limits: SourceBackedLimits,
        execution: Option<&'a ExecutionContext>,
        chain: &mut StreamChainHint<'_>,
    ) -> Result<Self> {
        let cursor = cfb
            .stream_cursor_at_hinted(path, start, chain)
            .map_err(SourceBackedError::from)?;
        Ok(Self {
            cursor,
            upper_bound,
            // `validate_sheet_offsets` runs at open, so `upper_bound` is the
            // selected sheet's validated end before the scan begins and the
            // clamp is exact from the first fill.
            fill_bound: start
                .saturating_add(limits.max_worksheet_scan_bytes)
                .min(upper_bound),
            position: start,
            window_start: start,
            window: Vec::new(),
            target: WORKSHEET_FIRST_WINDOW_BYTES,
            scanned_bytes: 0,
            scanned_records: 0,
            limits,
            execution,
            scratch: Vec::new(),
        })
    }

    /// Continue the scan of a sheet starting at `sheet_start` that a sink
    /// stopped: the limits count from the sheet start, as they did.
    fn resume(&mut self, sheet_start: u64, resume: ScanResume) {
        self.scanned_bytes = resume.scanned_bytes;
        self.scanned_records = resume.scanned_records;
        self.fill_bound = sheet_start
            .saturating_add(self.limits.max_worksheet_scan_bytes)
            .min(self.upper_bound);
    }

    /// One past the last stream offset resident in the window, which is also
    /// the cursor's position.
    fn filled_end(&self) -> u64 {
        self.window_start.saturating_add(self.window.len() as u64)
    }

    /// Whether the mean framed bytes per record framed so far exceeds the
    /// density bound.
    ///
    /// A sheet of large records reads ahead more bytes per window than the
    /// window saves in reads, because most of a large record is skipped rather
    /// than framed. The mean is recomputed for every fill, so it is its own
    /// hysteresis.
    fn dense_frames(&self) -> bool {
        self.scanned_records != 0
            && self.scanned_bytes / self.scanned_records as u64 > WORKSHEET_DENSE_FRAME_BYTES
    }

    /// End offset of one fill.
    ///
    /// Never below `need_end`: every check that gates `need_end` has already
    /// run against the sheet boundary and the byte limit, so a fill that
    /// stopped short of `need_end` would not advance and the scan would not
    /// terminate.
    fn fill_end(&mut self, need_end: u64, filled_end: u64) -> u64 {
        if self.dense_frames() {
            self.target = WORKSHEET_FIRST_WINDOW_BYTES;
            return need_end;
        }
        let end = filled_end
            .saturating_add(self.target)
            .clamp(need_end, self.fill_bound.max(need_end));
        self.target = self
            .target
            .saturating_mul(2)
            .min(WORKSHEET_MAX_WINDOW_BYTES);
        end
    }

    /// Ensures stream bytes `[position, need_end)` are resident.
    ///
    /// Every frame and every payload of a sheet whose records sit inside the
    /// current fill takes the resident test and nothing else, so the test is
    /// inlined into the frame loop and only the fill is a call returning a
    /// 48-byte `Result` through memory.
    #[inline]
    fn ensure(&mut self, need_end: u64) -> Result<()> {
        if need_end <= self.filled_end() {
            return Ok(());
        }
        self.fill(need_end)
    }

    /// Reads until stream bytes `[position, need_end)` are resident.
    ///
    /// Bytes already framed are dropped from the front, and one read appends
    /// the fill to the retained tail. The tail is at most one record frame,
    /// because a fill is issued only for bytes the current frame needs.
    #[inline(never)]
    fn fill(&mut self, need_end: u64) -> Result<()> {
        let filled_end = self.filled_end();
        let framed = usize::try_from(self.position.saturating_sub(self.window_start))
            .unwrap_or(usize::MAX)
            .min(self.window.len());
        if framed != 0 {
            self.window.drain(..framed);
            self.window_start = self.window_start.saturating_add(framed as u64);
        }
        let end = self.fill_end(need_end, filled_end);
        let extra = usize::try_from(end.saturating_sub(filled_end)).map_err(|_error| {
            SourceBackedError::ResourceLimit {
                resource: "worksheet window address space",
                observed: end,
                maximum: usize::MAX as u64,
            }
        })?;
        let resident = self.window.len();
        self.window
            .try_reserve_exact(extra)
            .map_err(|_error| SourceBackedError::Allocation {
                resource: "source-backed worksheet window",
                requested: resident.saturating_add(extra) as u64,
            })?;
        self.window.resize(resident + extra, 0);
        if let Err(error) = self.cursor.read_exact(&mut self.window[resident..]) {
            // A failed read leaves the destination undefined, so the window
            // keeps only the bytes earlier fills published.
            self.window.truncate(resident);
            return Err(SourceBackedError::from(error));
        }
        Ok(())
    }

    /// The four header bytes at the scan position, which `ensure` has made
    /// resident.
    ///
    /// One range index in place of four element indexes: `at` is clamped to the
    /// window length, so `at + 4` cannot overflow, and the range panics under
    /// exactly the condition the four element indexes panicked under,
    /// `at + 4 > window.len()`. Only the panic message differs, and `ensure`
    /// makes that state unreachable.
    fn frame_header(&self) -> [u8; 4] {
        let at = usize::try_from(self.position.saturating_sub(self.window_start))
            .unwrap_or(usize::MAX)
            .min(self.window.len());
        let header = &self.window[at..at + 4];
        [header[0], header[1], header[2], header[3]]
    }

    fn next_frame(&mut self) -> Result<WorksheetFrame> {
        self.check_execution()?;
        let cursor_position = self.position;
        if cursor_position
            .checked_add(4)
            .is_none_or(|value| value > self.upper_bound)
        {
            return Err(SourceBackedError::InvalidData(
                "BIFF worksheet has no complete record header before its boundary".into(),
            ));
        }
        // `max_worksheet_scan_bytes` fences the reads as well as the framing:
        // when fewer than four bytes of budget remain the header that would
        // prove the limit is crossed is not read, and the limit is reported
        // against the four bytes it would have taken.
        let header_bytes = self.scanned_bytes.saturating_add(4);
        if header_bytes > self.limits.max_worksheet_scan_bytes {
            return Err(SourceBackedError::ResourceLimit {
                resource: "worksheet scan bytes",
                observed: header_bytes,
                maximum: self.limits.max_worksheet_scan_bytes,
            });
        }
        self.ensure(cursor_position.saturating_add(4))?;
        let header = self.frame_header();
        let kind = u16::from_le_bytes([header[0], header[1]]);
        let payload_len = usize::from(u16::from_le_bytes([header[2], header[3]]));
        if payload_len > litchi_biff::MAX_RECORD_BYTES {
            return Err(SourceBackedError::ResourceLimit {
                resource: "BIFF record bytes",
                observed: payload_len as u64,
                maximum: litchi_biff::MAX_RECORD_BYTES as u64,
            });
        }
        let frame_len = 4_u64.checked_add(payload_len as u64).ok_or_else(|| {
            SourceBackedError::InvalidData("BIFF worksheet frame overflows".into())
        })?;
        let next = cursor_position.checked_add(frame_len).ok_or_else(|| {
            SourceBackedError::InvalidData("BIFF worksheet offset overflows".into())
        })?;
        if next > self.upper_bound {
            return Err(SourceBackedError::InvalidData(
                "BIFF worksheet record exceeds its BoundSheet boundary".into(),
            ));
        }
        let Some(records) = self.scanned_records.checked_add(1) else {
            return Err(SourceBackedError::ResourceLimit {
                resource: "worksheet scan records",
                observed: u64::MAX,
                maximum: self.limits.max_worksheet_scan_records as u64,
            });
        };
        if records > self.limits.max_worksheet_scan_records {
            return Err(SourceBackedError::ResourceLimit {
                resource: "worksheet scan records",
                observed: records as u64,
                maximum: self.limits.max_worksheet_scan_records as u64,
            });
        }
        let Some(bytes) = self.scanned_bytes.checked_add(frame_len) else {
            return Err(SourceBackedError::ResourceLimit {
                resource: "worksheet scan bytes",
                observed: u64::MAX,
                maximum: self.limits.max_worksheet_scan_bytes,
            });
        };
        if bytes > self.limits.max_worksheet_scan_bytes {
            return Err(SourceBackedError::ResourceLimit {
                resource: "worksheet scan bytes",
                observed: bytes,
                maximum: self.limits.max_worksheet_scan_bytes,
            });
        }
        self.scanned_records = records;
        self.scanned_bytes = bytes;
        self.position = cursor_position.saturating_add(4);
        Ok(WorksheetFrame { kind, payload_len })
    }

    /// Makes one framed payload resident and advances past it, returning where
    /// it sits in the window.
    fn consume_payload(&mut self, frame: &WorksheetFrame) -> Result<std::ops::Range<usize>> {
        self.check_execution()?;
        let end = self.position.saturating_add(frame.payload_len as u64);
        self.ensure(end)?;
        let at = usize::try_from(self.position.saturating_sub(self.window_start))
            .unwrap_or(usize::MAX)
            .min(self.window.len());
        self.position = end;
        Ok(at..at + frame.payload_len)
    }

    fn read_payload(&mut self, frame: &WorksheetFrame) -> Result<&[u8]> {
        let payload = self.consume_payload(frame)?;
        Ok(&self.window[payload])
    }

    fn take_payload(&mut self, frame: &WorksheetFrame) -> Result<Vec<u8>> {
        let payload = self.consume_payload(frame)?;
        let mut taken = std::mem::take(&mut self.scratch);
        taken.clear();
        taken
            .try_reserve_exact(payload.len())
            .map_err(|_error| SourceBackedError::Allocation {
                resource: "source-backed worksheet payload",
                requested: payload.len() as u64,
            })?;
        taken.extend_from_slice(&self.window[payload]);
        Ok(taken)
    }

    fn recycle_payload(&mut self, payload: Vec<u8>) {
        self.scratch = payload;
    }

    /// Advances past a payload the caller does not frame, interpret or
    /// publish.
    ///
    /// No read is issued for it. Bytes a fill taken to frame earlier records
    /// already carries are passed in the window; a payload that ends past the
    /// filled end is passed by moving the cursor, which reads nothing, and the
    /// window is dropped so the next fill starts after the payload.
    fn skip_payload(&mut self, frame: &WorksheetFrame) -> Result<()> {
        self.check_execution()?;
        let end = self.position.saturating_add(frame.payload_len as u64);
        let filled_end = self.filled_end();
        if end <= filled_end {
            self.position = end;
            return Ok(());
        }
        self.cursor
            .skip_forward(end.saturating_sub(filled_end))
            .map_err(SourceBackedError::from)?;
        self.window.clear();
        self.window_start = end;
        self.position = end;
        Ok(())
    }

    /// Advances past an embedded substream whose BOF was just framed and
    /// skipped, through its matching EOF (nested substreams included).
    fn skip_embedded_substream(&mut self) -> Result<()> {
        let mut depth = 1_usize;
        while depth > 0 {
            let frame = self.next_frame()?;
            match frame.kind {
                BOF => depth += 1,
                EOF => depth -= 1,
                _ => {},
            }
            self.skip_payload(&frame)?;
        }
        Ok(())
    }

    /// Honours the caller's cooperative cancellation, twice per framed record.
    ///
    /// Most callers pass no execution context, and that case is a null test
    /// which is inlined into the frame loop rather than a call returning a
    /// 48-byte `Result` through memory.
    #[inline]
    fn check_execution(&self) -> Result<()> {
        match self.execution {
            None => Ok(()),
            Some(context) => context.check().map_err(SourceBackedError::from),
        }
    }
}

fn check_text_state(owner: &SourceInner, execution: Option<&ExecutionContext>) -> Result<()> {
    check_text_cancellation(execution)?;
    owner.ensure_current()
}

/// The cancellation half of [`check_text_state`], for the row loop, where the
/// source observation is taken one call deeper.
///
/// [`write_text_sheet`] emits rows out of the map [`scan_text_sheet`] already
/// collected and fenced; it consumes no source byte. Every byte it emits goes
/// through [`SourceCheckedTextSink`], which observes the source immediately
/// before the write and again immediately after it, so a per-row observation
/// here would sit between two in-memory steps and re-prove what the sink's
/// leading observation proves a moment later. Cancellation is not in the same
/// position: a row whose object the writer skips reaches no sink call at all,
/// so the row loop keeps its own cancellation granularity.
fn check_text_cancellation(execution: Option<&ExecutionContext>) -> Result<()> {
    if let Some(context) = execution {
        context.check().map_err(SourceBackedError::from)?;
    }
    Ok(())
}

fn map_text_output_error(
    error: TextOutputError<SourceBackedError>,
    collector_failure: Option<SourceBackedError>,
) -> SourceBackedError {
    match error {
        TextOutputError::Document { source, .. } => source,
        TextOutputError::Limit { limit, .. } => SourceBackedError::ResourceLimit {
            resource: "text output",
            observed: limit.observed(),
            maximum: limit.limit(),
        },
        TextOutputError::Sink { source, .. } => {
            collector_failure.unwrap_or(SourceBackedError::Io(source))
        },
        TextOutputError::NonDeterministicFragments { .. } => SourceBackedError::InvalidData(
            "source-backed XLS text fragments were not deterministic".into(),
        ),
        _ => SourceBackedError::InvalidData("unsupported text output error".into()),
    }
}

fn scan_text_sheet(
    owner: &SourceInner,
    sheet: &SheetEntry,
    refs: &[&str],
    execution: Option<&ExecutionContext>,
    cell_budget: &mut TextCellBudget,
    strings: &mut SharedStringResolver<'_>,
    sheet_chain: &mut StreamChainHint<'_>,
) -> Result<SourceTextSheet> {
    let mut collected = SourceTextSheet::new();
    let mut scan = WorksheetScan::new(
        &owner.cfb,
        refs,
        sheet.start,
        sheet.end,
        owner.limits,
        execution,
        sheet_chain,
    )?;
    let mut pending_formula = None;
    // A recalculation placeholder waits one record: a following STRING is
    // its cached result (`formula_has_recalculation_placeholder`).
    let mut placeholder_formula: Option<CellRecord> = None;
    let mut first = true;

    loop {
        let frame = scan.next_frame()?;
        if first {
            first = false;
            if frame.kind != BOF {
                return Err(SourceBackedError::InvalidData(
                    "BoundSheet8 position does not point to a BIFF worksheet BOF".into(),
                ));
            }
            let payload = scan.read_payload(&frame)?;
            validate_worksheet_bof(payload)?;
            continue;
        }
        if let Some(mut formula) = placeholder_formula.take() {
            if frame.kind == STRING {
                if let CellRecord::Formula { value, .. } = &mut formula {
                    *value = FormulaValue::StringPending;
                }
                pending_formula = Some(formula);
            } else {
                collect_source_cell(
                    &formula,
                    owner,
                    &mut collected,
                    execution,
                    cell_budget,
                    strings,
                )?;
            }
        }
        if frame.kind == EOF {
            if frame.payload_len != 0 {
                return Err(SourceBackedError::InvalidData(
                    "BIFF worksheet EOF has a non-empty payload".into(),
                ));
            }
            if pending_formula.is_some() {
                return Err(SourceBackedError::InvalidData(
                    "string-valued FORMULA lacks STRING result".into(),
                ));
            }
            return Ok(collected);
        }

        if let Some(mut formula) = pending_formula.take() {
            if frame.kind == STRING {
                let payload = scan.take_payload(&frame)?;
                let mut continues = Vec::new();
                let text = loop {
                    match crate::utils::decode_string_record(&payload, &continues)
                        .map_err(SourceBackedError::Parse)?
                    {
                        crate::utils::StringRecordDecode::Complete(text) => break text,
                        crate::utils::StringRecordDecode::NeedContinue => {
                            let next = scan.next_frame()?;
                            if next.kind != CONTINUE {
                                return Err(SourceBackedError::InvalidData(
                                    "FORMULA string result continuation is not CONTINUE".into(),
                                ));
                            }
                            continues.try_reserve(1).map_err(|_error| {
                                SourceBackedError::Allocation {
                                    resource: "formula STRING continuations",
                                    requested: 1,
                                }
                            })?;
                            continues.push(scan.take_payload(&next)?);
                        },
                    }
                };
                scan.recycle_payload(payload);
                if let CellRecord::Formula { value, .. } = &mut formula {
                    *value = FormulaValue::String(text);
                }
                collect_source_cell(
                    &formula,
                    owner,
                    &mut collected,
                    execution,
                    cell_budget,
                    strings,
                )?;
                continue;
            }
            if !matches!(frame.kind, 0x0221 | 0x0236 | 0x04BC | 0x0091) {
                return Err(SourceBackedError::InvalidData(
                    "string-valued FORMULA is not followed by STRING".into(),
                ));
            }
            pending_formula = Some(formula);
        }

        if frame.kind == STRING {
            return Err(SourceBackedError::InvalidData(
                "STRING record has no pending FORMULA result".into(),
            ));
        }

        if frame.kind == BOF {
            // An embedded chart substream (`[MS-XLS]` 2.1.7.20.6 OBJECTS):
            // its data-cache Number and Label records are the chart's, not
            // cells of this worksheet, as the eager parser reads them.
            scan.skip_payload(&frame)?;
            scan.skip_embedded_substream()?;
            continue;
        }
        match frame.kind {
            0x0200 => {
                let payload = scan.read_payload(&frame)?;
                if let Ok(dimensions) = DimensionsRecord::parse(payload) {
                    collected.update_extent(
                        u64::from(dimensions.last_row),
                        u64::from(dimensions.last_col),
                        cell_budget,
                    )?;
                }
            },
            0x0006 => {
                let payload = scan.read_payload(&frame)?;
                let placeholder = crate::records::formula_has_recalculation_placeholder(payload);
                let cell = CellRecord::parse(frame.kind, payload, &owner.encoding)
                    .map_err(SourceBackedError::Parse)?;
                if matches!(
                    cell,
                    CellRecord::Formula {
                        value: FormulaValue::StringPending,
                        ..
                    }
                ) {
                    pending_formula = Some(cell);
                } else if placeholder {
                    placeholder_formula = Some(cell);
                } else {
                    collect_source_cell(
                        &cell,
                        owner,
                        &mut collected,
                        execution,
                        cell_budget,
                        strings,
                    )?;
                }
            },
            0x0201 | 0x0203 | 0x0204 | 0x00d6 | 0x0205 | 0x027E | 0x00FD => {
                let payload = scan.read_payload(&frame)?;
                let cell = CellRecord::parse(frame.kind, payload, &owner.encoding)
                    .map_err(SourceBackedError::Parse)?;
                owner.check_label_text(frame.kind, payload);
                collect_source_cell(
                    &cell,
                    owner,
                    &mut collected,
                    execution,
                    cell_budget,
                    strings,
                )?;
            },
            0x00BD => {
                let payload = scan.read_payload(&frame)?;
                for cell in CellRecord::parse_mul_rk(payload).map_err(SourceBackedError::Parse)? {
                    collect_source_cell(
                        &cell,
                        owner,
                        &mut collected,
                        execution,
                        cell_budget,
                        strings,
                    )?;
                }
            },
            0x00BE => {
                let payload = scan.read_payload(&frame)?;
                for cell in
                    CellRecord::parse_mul_blank(payload).map_err(SourceBackedError::Parse)?
                {
                    collect_source_cell(
                        &cell,
                        owner,
                        &mut collected,
                        execution,
                        cell_budget,
                        strings,
                    )?;
                }
            },
            _ => scan.skip_payload(&frame)?,
        }
    }
}

fn write_text_sheet<'options, 'output, W: Write + ?Sized>(
    sheet: &SourceTextSheet,
    writer: &mut SequentialTextWriter<'options, 'output, W>,
    execution: Option<&ExecutionContext>,
) -> std::result::Result<(), TextOutputError<SourceBackedError>> {
    let mut row = 0_u16;
    loop {
        check_text_cancellation(execution).map_err(|source| writer.document_error(source))?;
        let mut value = String::new();
        let mut column = 0_u16;
        loop {
            if column != 0 {
                value.try_reserve(1).map_err(|_error| {
                    writer.document_error(SourceBackedError::Allocation {
                        resource: "source-backed text row",
                        requested: 1,
                    })
                })?;
                value.push('\t');
            }
            if let Some(cell) = sheet.cells.get(&(row, column)) {
                append_source_cell_text(&mut value, cell)
                    .map_err(|source| writer.document_error(source))?;
            }
            if column == sheet.max_col {
                break;
            }
            column = column.checked_add(1).ok_or_else(|| {
                writer.document_error(SourceBackedError::InvalidData(
                    "source-backed XLS text column overflow".into(),
                ))
            })?;
        }
        writer.write_object(TextObjectKind::Paragraph, &value)?;
        if row == sheet.max_row {
            break;
        }
        row = row.checked_add(1).ok_or_else(|| {
            writer.document_error(SourceBackedError::InvalidData(
                "source-backed XLS text row overflow".into(),
            ))
        })?;
    }
    Ok(())
}

/// Write one worksheet in the sparse layout: a line for each cell whose
/// text is not empty, in row-major order, as [`SheetTextLayout::Sparse`]
/// defines it.
fn write_sparse_text_sheet<'options, 'output, W: Write + ?Sized>(
    name: &str,
    sheet: &SourceTextSheet,
    writer: &mut SequentialTextWriter<'options, 'output, W>,
    execution: Option<&ExecutionContext>,
) -> std::result::Result<(), TextOutputError<SourceBackedError>> {
    let mut positions = Vec::new();
    positions
        .try_reserve_exact(sheet.cells.len())
        .map_err(|_error| {
            writer.document_error(SourceBackedError::Allocation {
                resource: "source-backed sparse text cells",
                requested: u64::try_from(sheet.cells.len()).unwrap_or(u64::MAX),
            })
        })?;
    positions.extend(sheet.cells.keys().copied());
    positions.sort_unstable();
    let mut text = String::new();
    let mut line = String::new();
    for position in positions {
        check_text_cancellation(execution).map_err(|source| writer.document_error(source))?;
        let Some(cell) = sheet.cells.get(&position) else {
            continue;
        };
        text.clear();
        append_source_cell_text(&mut text, cell).map_err(|source| writer.document_error(source))?;
        if text.is_empty() {
            continue;
        }
        line.clear();
        litchi_core::text_output::push_sparse_cell_reference(
            &mut line,
            name,
            u32::from(position.0) + 1,
            u32::from(position.1) + 1,
        );
        litchi_core::text_output::push_sparse_cell_text(&mut line, &text);
        writer.write_object(TextObjectKind::Paragraph, &line)?;
    }
    Ok(())
}

struct TextByteCounter {
    bytes: usize,
}

impl fmt::Write for TextByteCounter {
    fn write_str(&mut self, value: &str) -> fmt::Result {
        self.bytes = self.bytes.checked_add(value.len()).ok_or(fmt::Error)?;
        Ok(())
    }
}

fn append_counted_text<F>(output: &mut String, render: F) -> Result<()>
where
    F: Fn(&mut dyn fmt::Write) -> fmt::Result,
{
    let mut counter = TextByteCounter { bytes: 0 };
    render(&mut counter).map_err(|_error| {
        SourceBackedError::InvalidData("text formatting length overflow".into())
    })?;
    let additional = u64::try_from(counter.bytes).unwrap_or(u64::MAX);
    let current = u64::try_from(output.len()).unwrap_or(u64::MAX);
    current
        .checked_add(additional)
        .ok_or(SourceBackedError::Allocation {
            resource: "source-backed text row",
            requested: u64::MAX,
        })?;
    output
        .try_reserve(counter.bytes)
        .map_err(|_error| SourceBackedError::Allocation {
            resource: "source-backed text row",
            requested: counter.bytes as u64,
        })?;
    render(output).map_err(|_error| SourceBackedError::InvalidData("text formatting failed".into()))
}

fn append_source_cell_text(
    output: &mut String,
    value: &litchi_core::sheet::CellValue,
) -> Result<()> {
    match value {
        litchi_core::sheet::CellValue::Empty => Ok(()),
        litchi_core::sheet::CellValue::Bool(value) => append_counted_text(output, |writer| {
            fmt::Write::write_str(writer, if *value { "TRUE" } else { "FALSE" })
        }),
        litchi_core::sheet::CellValue::Int(value) => {
            append_counted_text(output, |writer| fmt::write(writer, format_args!("{value}")))
        },
        litchi_core::sheet::CellValue::Float(value)
        | litchi_core::sheet::CellValue::DateTime(value) => {
            append_counted_text(output, |writer| fmt::write(writer, format_args!("{value}")))
        },
        litchi_core::sheet::CellValue::String(value)
        | litchi_core::sheet::CellValue::Error(value) => {
            append_counted_text(output, |writer| fmt::Write::write_str(writer, value))
        },
        litchi_core::sheet::CellValue::Formula {
            formula,
            cached_value,
            ..
        } => match cached_value.as_deref() {
            Some(litchi_core::sheet::CellValue::Empty) | None => {
                append_counted_text(output, |writer| {
                    fmt::Write::write_char(writer, '=')?;
                    fmt::Write::write_str(writer, formula)
                })
            },
            Some(value) => append_source_cell_text(output, value),
        },
    }
}

fn validate_worksheet_bof(payload: &[u8]) -> Result<()> {
    let bof = BofRecord::parse(payload).map_err(SourceBackedError::Parse)?;
    if bof.version as u16 != BIFF8 {
        return Err(SourceBackedError::Parse(Error::UnsupportedBiffVersion(
            bof.version as u16,
        )));
    }
    if payload.len() < 4 {
        return Err(SourceBackedError::Parse(Error::InvalidLength {
            expected: 4,
            found: payload.len(),
        }));
    }
    let substream_type = bof.substream_type;
    if substream_type != WORKSHEET_BOF_TYPE {
        return Err(SourceBackedError::InvalidData(
            "BoundSheet8 position does not point to a worksheet BOF".into(),
        ));
    }
    Ok(())
}

/// What one worksheet scan does with each cell record it parses.
///
/// A selected-cell query and a whole-sheet walk run the *identical* frame
/// loop over the identical checks in the identical order; they differ only in
/// what they do with a parsed record, and in whether a string-valued `FORMULA`
/// has to be held back until its `STRING` result arrives. Monomorphizing the
/// loop over this trait keeps the selected-cell path exactly as it was while
/// giving the whole-sheet walk **one** validated scan instead of one per cell.
trait CellSink {
    /// Observes the already-validated seek to the worksheet start. Only an
    /// optional index builder retains its position; ordinary sinks do nothing.
    fn started(&mut self, _chain: &StreamChainHint<'_>) {}

    /// Consumes one parsed cell record.
    ///
    /// Every implementation validates the record's XF index first, for every
    /// record, so that a malformed cell format is refused wherever it sits.
    fn accept(
        &mut self,
        record: &CellRecord,
        occurrence: CellOccurrence,
        scan: &ScanContext<'_>,
        strings: &mut SharedStringResolver<'_>,
    ) -> Result<()>;

    /// Whether this string-valued `FORMULA` must be held until its `STRING`
    /// result arrives.
    ///
    /// A selected-cell query holds back only the target, because every other
    /// cell's value is discarded anyway; a whole-sheet walk holds back all of
    /// them, because it reports every one.
    fn defers_string_formula(&self, record: &CellRecord) -> bool;

    /// Whether the sink reads anything out of the record at this position
    /// beyond its XF index.
    ///
    /// A sink that answers `false` still gets the record **validated** — the
    /// scan hands the payload to [`CellRecord::measure`], which runs every
    /// check `CellRecord::parse` runs — and then gets
    /// [`CellSink::accept_measured`] instead of `accept`. Nothing is skipped;
    /// what is skipped is the `String` a `Label` transcodes, the `Vec<u8>` a
    /// `Formula` copies, and the 88-byte record that carries them.
    ///
    /// The scan decides this from the four header bytes every cell record
    /// opens with, which both parses read identically, so the answer can never
    /// change which bytes are checked.
    fn wants(&self, row: u16, col: u16) -> bool;

    /// [`CellSink::wants`] for a `FORMULA` record. The cell cursor's
    /// validating scan parses formulas only, to learn whether one needs the
    /// workbook's name tables to render.
    fn wants_formula(&self, row: u16, col: u16) -> bool {
        self.wants(row, col)
    }

    /// Consumes one validated cell record the sink does not want.
    ///
    /// Every implementation applies the Excel-compatible cell-XF repair,
    /// exactly as [`CellSink::accept`] does and in the same position, so that
    /// a cell format Excel would substitute is repaired and recorded wherever
    /// it sits whether or not the sink keeps the cell.
    fn accept_measured(
        &mut self,
        measured: &MeasuredCell,
        occurrence: CellOccurrence,
        scan: &ScanContext<'_>,
    ) -> Result<()> {
        let _ = occurrence;
        scan.owner
            .check_cell_xf(scan.formatting, measured.xf_index, measured.row);
        Ok(())
    }

    /// Whether the scan may stop at the next record boundary that leaves no
    /// string-valued `FORMULA` waiting for its `STRING` (the cell cursor's
    /// batch is full). Every other sink scans to the EOF.
    fn stop(&self) -> bool {
        false
    }
}

/// Where a scan a sink stopped resumes: the next record boundary, with the
/// scan's limit counters, so a resumed scan charges the worksheet's byte and
/// record limits exactly as one uninterrupted scan does.
#[derive(Debug, Clone, Copy)]
struct ScanResume {
    position: u64,
    scanned_bytes: u64,
    scanned_records: usize,
}

/// The per-scan constants every sink needs, gathered once so that the frame
/// loop hands a sink two pointers instead of four.
struct ScanContext<'a> {
    owner: &'a SourceInner,
    formatting: &'a Formatting,
    execution: Option<&'a ExecutionContext>,
}

/// Source location metadata for one stored-cell occurrence.  It is passed to
/// sinks only while a scan already owns the corresponding validated frame;
/// the private query-index sink uses it to retain locators without changing
/// the ordinary visitor result.
#[derive(Clone, Copy)]
struct CellOccurrence {
    stream_offset: u64,
    kind: u16,
    ordinal: u16,
}

/// The selected-cell sink: exactly what `process_cell` did before this scan
/// loop was shared.
struct TargetCell<'a, const COLLECT_INDEX: bool> {
    row: u16,
    column: u16,
    found: Option<SourceBackedCell>,
    index: Option<IndexCandidate<'a>>,
}

impl<const COLLECT_INDEX: bool> CellSink for TargetCell<'_, COLLECT_INDEX> {
    fn started(&mut self, chain: &StreamChainHint<'_>) {
        if COLLECT_INDEX && let Some(index) = self.index.as_mut() {
            index.set_chain_checkpoint(chain.checkpoint());
        }
    }

    #[inline]
    fn accept(
        &mut self,
        record: &CellRecord,
        occurrence: CellOccurrence,
        scan: &ScanContext<'_>,
        strings: &mut SharedStringResolver<'_>,
    ) -> Result<()> {
        scan.owner
            .check_cell_xf(scan.formatting, cell_xf_index(record), record.row());
        if COLLECT_INDEX && let Some(index) = self.index.as_mut() {
            index.push(CellSlot {
                stream_offset: occurrence.stream_offset,
                row: record.row(),
                column: record.col(),
                kind: occurrence.kind,
                xf: cell_xf_index(record),
                ordinal: occurrence.ordinal,
            });
        }
        if record.row() != self.row || record.col() != self.column {
            return Ok(());
        }
        if let Some(target) = target_cell_value(record, scan.owner, scan.execution, strings)? {
            if COLLECT_INDEX
                && matches!(record, CellRecord::LabelSst { .. })
                && let Some(index) = self.index.as_mut()
            {
                // Capture only after target_cell_value has completed: this
                // keeps SST errors and their existing precedence unchanged.
                index.set_sst_chain_checkpoint(&strings.chain);
            }
            self.found = Some(SourceBackedCell {
                sst: target.sst,
                formula: matches!(record, CellRecord::Formula { .. }),
                formula_text: target.formula,
                xf: cell_xf_index(record),
                row: u32::from(self.row),
                column: u32::from(self.column),
                value: target.value,
            });
        }
        Ok(())
    }

    #[inline]
    fn accept_measured(
        &mut self,
        measured: &MeasuredCell,
        occurrence: CellOccurrence,
        scan: &ScanContext<'_>,
    ) -> Result<()> {
        scan.owner
            .check_cell_xf(scan.formatting, measured.xf_index, measured.row);
        if COLLECT_INDEX && let Some(index) = self.index.as_mut() {
            index.push(CellSlot {
                stream_offset: occurrence.stream_offset,
                row: measured.row,
                column: measured.col,
                kind: occurrence.kind,
                xf: measured.xf_index,
                ordinal: occurrence.ordinal,
            });
        }
        Ok(())
    }

    #[inline]
    fn defers_string_formula(&self, record: &CellRecord) -> bool {
        record.row() == self.row && record.col() == self.column
    }

    #[inline]
    fn wants(&self, row: u16, col: u16) -> bool {
        row == self.row && col == self.column
    }
}

/// Converts a validated selected-cell record using the exact target-query
/// shared-string distinction.  In particular, a missing SST is the typed
/// `SST not available` value returned by `resolve_shared_string_inner`; the
/// text-projection helper intentionally uses a different diagnostic and must
/// not serve indexed query hits.
fn target_cell_value(
    record: &CellRecord,
    owner: &SourceInner,
    execution: Option<&ExecutionContext>,
    strings: &mut SharedStringResolver<'_>,
) -> Result<Option<SelectedCell>> {
    let cell = Cell::from_record_with_formula_context(record, None, None, Some(&owner.formatting));
    let value = if let Some(string_index) = cell.shared_string_index() {
        resolve_shared_string(owner, string_index, execution, strings)?
    } else {
        cell.value().clone()
    };
    Ok(Some(SelectedCell {
        sst: cell.shared_string_index().unwrap_or(u32::MAX),
        value,
        formula: cell.rendered_formula().cloned(),
    }))
}

/// One selected cell's semantic value and context-free rendered formula.
struct SelectedCell {
    sst: u32,
    value: litchi_core::sheet::CellValue,
    formula: Option<crate::formula::Rendered>,
}

/// Report every stored cell in order, with formula scratch scoped to this scan.
struct VisitCells<F> {
    visitor: F,
    formulas: crate::formula::StreamRenderer,
}

impl<F> CellSink for VisitCells<F>
where
    F: FnMut(SourceBackedCell) -> Result<()>,
{
    fn accept(
        &mut self,
        record: &CellRecord,
        _occurrence: CellOccurrence,
        scan: &ScanContext<'_>,
        strings: &mut SharedStringResolver<'_>,
    ) -> Result<()> {
        scan.owner
            .check_cell_xf(scan.formatting, cell_xf_index(record), record.row());
        // Resolve SST references directly, without constructing a temporary
        // missing-SST error and discarding it for each string cell.
        let (value, formula_text) = match record {
            CellRecord::LabelSst { sst_index, .. } => (
                resolve_shared_string(scan.owner, *sst_index, scan.execution, strings)?,
                None,
            ),
            // A streamed formula needs its value and both spellings only
            // once. Decode the borrowed tokens without building a lazy Cell.
            CellRecord::Formula {
                formula,
                value,
                metadata,
                ..
            } => (
                value_from_record(record, Some(scan.formatting)).expect("a formula has a value"),
                self.formulas.render(formula).or_else(|| {
                    if matches!(value, FormulaValue::Empty) && metadata.always_calculate() {
                        crate::formula::render_cell_result(formula, None, true)
                    } else {
                        None
                    }
                }),
            ),
            _ => (
                value_from_record(record, Some(scan.formatting)).expect("non-SST cell has a value"),
                None,
            ),
        };
        (self.visitor)(SourceBackedCell {
            sst: match record {
                CellRecord::LabelSst { sst_index, .. } => *sst_index,
                _ => u32::MAX,
            },
            formula: matches!(record, CellRecord::Formula { .. }),
            formula_text,
            xf: cell_xf_index(record),
            row: u32::from(record.row()),
            column: u32::from(record.col()),
            value,
        })
    }

    fn defers_string_formula(&self, _record: &CellRecord) -> bool {
        true
    }

    /// A whole-sheet walk reports every stored cell, so it wants every record
    /// materialized and never reaches the measure-only path.
    fn wants(&self, _row: u16, _col: u16) -> bool {
        true
    }
}

/// Whether `sink` wants the cell record in `payload` materialized.
///
/// Every BIFF8 cell record this scan parses opens with `rw` and `col`, two
/// little-endian `u16`s at offsets 0 and 2 (`[MS-XLS]` 2.5.19 `Cell`), so the
/// position is readable before either parse commits. A payload too short to
/// carry them is answered `true`, which hands it to the materializing parse and
/// therefore to exactly the refusal it always produced; the measure-only path
/// never sees a record whose length checks have not been decided by the parse
/// they belong to.
#[inline]
fn wants_record<S: CellSink + ?Sized>(sink: &S, payload: &[u8]) -> bool {
    payload.get(..4).is_none_or(|head| {
        sink.wants(
            u16::from_le_bytes([head[0], head[1]]),
            u16::from_le_bytes([head[2], head[3]]),
        )
    })
}

/// [`wants_record`] for a `FORMULA` record.
fn wants_formula_record<S: CellSink + ?Sized>(sink: &S, payload: &[u8]) -> bool {
    payload.get(..4).is_none_or(|head| {
        sink.wants_formula(
            u16::from_le_bytes([head[0], head[1]]),
            u16::from_le_bytes([head[2], head[3]]),
        )
    })
}

/// Scans one worksheet substream to its EOF, handing every parsed cell record
/// to `sink`.
///
/// The caller has already taken the leading cancellation check and freshness
/// fence; this function takes the trailing pair when the scan reaches EOF, so
/// that every operation built on it keeps the same two-observation bracket a
/// selected-cell query always had.
fn scan_worksheet<S: CellSink>(
    owner: &Arc<SourceInner>,
    sheet_index: usize,
    execution: Option<&ExecutionContext>,
    sink: &mut S,
) -> Result<()> {
    scan_worksheet_from(owner, sheet_index, execution, sink, None).map(|_| ())
}

/// [`scan_worksheet`] from the sheet's BOF, or from where a stopped scan
/// left off. Returns where to resume when the sink stopped the scan, `None`
/// once the scan reached the worksheet's EOF.
fn scan_worksheet_from<S: CellSink>(
    owner: &Arc<SourceInner>,
    sheet_index: usize,
    execution: Option<&ExecutionContext>,
    sink: &mut S,
    resume: Option<ScanResume>,
) -> Result<Option<ScanResume>> {
    let sheet = owner
        .sheets
        .get(sheet_index)
        .ok_or_else(|| SourceBackedError::WorksheetNotFound(sheet_index.to_string()))?;
    let refs = owner
        .workbook_path
        .iter()
        .map(String::as_str)
        .collect::<Vec<_>>();
    let mut strings = SharedStringResolver::new(owner, &refs);
    let mut pending_formula = None;
    // A recalculation placeholder waits one record: a following STRING is
    // its cached result (`formula_has_recalculation_placeholder`).
    let mut placeholder_formula: Option<(CellRecord, CellOccurrence)> = None;
    let context = ScanContext {
        owner,
        formatting: &owner.formatting,
        execution,
    };
    // A selected-cell query and a whole-sheet walk each construct one cursor,
    // so there is no earlier position on this stream to resume from: a fresh
    // hint is exactly the cold walk `stream_cursor_at` performed.
    let mut sheet_chain = owner.cfb.chain_hint();
    let mut scan = WorksheetScan::new(
        &owner.cfb,
        &refs,
        resume.map_or(sheet.start, |resume| resume.position),
        sheet.end,
        owner.limits,
        execution,
        &mut sheet_chain,
    )?;
    if let Some(resume) = resume {
        scan.resume(sheet.start, resume);
    }
    sink.started(&sheet_chain);
    let mut first = resume.is_none();
    let mut link_span: Option<(u64, u64)> = None;
    let mut has_tables = false;
    loop {
        if pending_formula.is_none() && placeholder_formula.is_none() && sink.stop() {
            finish_scan(owner, execution)?;
            return Ok(Some(ScanResume {
                position: scan.position,
                scanned_bytes: scan.scanned_bytes,
                scanned_records: scan.scanned_records,
            }));
        }
        let frame = scan.next_frame()?;
        let frame_offset = scan.position.saturating_sub(4);
        if first {
            first = false;
            if frame.kind != BOF {
                return Err(SourceBackedError::InvalidData(
                    "BoundSheet8 position does not point to a BIFF worksheet BOF".into(),
                ));
            }
            let payload = scan.read_payload(&frame)?;
            validate_worksheet_bof(payload)?;
            continue;
        }
        if let Some((mut formula, occurrence)) = placeholder_formula.take() {
            if frame.kind == STRING {
                if let CellRecord::Formula { value, .. } = &mut formula {
                    *value = FormulaValue::StringPending;
                }
            }
            if frame.kind == STRING && sink.defers_string_formula(&formula) {
                pending_formula = Some((formula, occurrence));
            } else {
                sink.accept(&formula, occurrence, &context, &mut strings)?;
            }
        }
        if frame.kind == EOF {
            if frame.payload_len != 0 {
                return Err(SourceBackedError::InvalidData(
                    "BIFF worksheet EOF has a non-empty payload".into(),
                ));
            }
            if pending_formula.is_some() {
                return Err(SourceBackedError::InvalidData(
                    "string-valued FORMULA lacks STRING result".into(),
                ));
            }
            finish_scan(owner, execution)?;
            // A lookup, cursor validation or whole-sheet visit can all
            // establish the bounds. Never publish a partial cursor batch.
            if resume.is_none() {
                let _ = sheet.link_span.set(link_span);
                let _ = sheet.has_tables.set(has_tables);
            }
            return Ok(None);
        }
        if let Some((mut formula, occurrence)) = pending_formula.take() {
            if frame.kind == STRING {
                let payload = scan.take_payload(&frame)?;
                let mut continues = Vec::new();
                let text = loop {
                    match crate::utils::decode_string_record(&payload, &continues)
                        .map_err(SourceBackedError::Parse)?
                    {
                        crate::utils::StringRecordDecode::Complete(text) => break text,
                        crate::utils::StringRecordDecode::NeedContinue => {
                            let next = scan.next_frame()?;
                            if next.kind != CONTINUE {
                                return Err(SourceBackedError::InvalidData(
                                    "FORMULA string result continuation is not CONTINUE".into(),
                                ));
                            }
                            continues.try_reserve(1).map_err(|_error| {
                                SourceBackedError::Allocation {
                                    resource: "formula STRING continuations",
                                    requested: 1,
                                }
                            })?;
                            continues.push(scan.take_payload(&next)?);
                        },
                    }
                };
                scan.recycle_payload(payload);
                if let CellRecord::Formula { value, .. } = &mut formula {
                    *value = FormulaValue::String(text);
                }
                sink.accept(&formula, occurrence, &context, &mut strings)?;
                continue;
            }
            if !matches!(frame.kind, 0x0221 | 0x0236 | 0x04BC | 0x0091) {
                return Err(SourceBackedError::InvalidData(
                    "string-valued FORMULA is not followed by STRING".into(),
                ));
            }
            pending_formula = Some((formula, occurrence));
        }

        if frame.kind == BOF {
            // An embedded chart substream (`[MS-XLS]` 2.1.7.20.6 OBJECTS):
            // its data-cache Number and Label records are the chart's, not
            // cells of this worksheet, as the eager parser reads them.
            scan.skip_payload(&frame)?;
            scan.skip_embedded_substream()?;
            continue;
        }
        match frame.kind {
            0x0006 => {
                let payload = scan.read_payload(&frame)?;
                if !wants_formula_record(sink, payload) {
                    let measured = CellRecord::measure(frame.kind, payload, &owner.encoding)
                        .map_err(SourceBackedError::Parse)?;
                    sink.accept_measured(
                        &measured,
                        CellOccurrence {
                            stream_offset: frame_offset,
                            kind: frame.kind,
                            ordinal: 0,
                        },
                        &context,
                    )?;
                    continue;
                }
                let placeholder = crate::records::formula_has_recalculation_placeholder(payload);
                let cell = CellRecord::parse(frame.kind, payload, &owner.encoding)
                    .map_err(SourceBackedError::Parse)?;
                if placeholder
                    && !matches!(
                        cell,
                        CellRecord::Formula {
                            value: FormulaValue::StringPending,
                            ..
                        }
                    )
                {
                    placeholder_formula = Some((
                        cell,
                        CellOccurrence {
                            stream_offset: frame_offset,
                            kind: frame.kind,
                            ordinal: 0,
                        },
                    ));
                    continue;
                }
                if matches!(
                    cell,
                    CellRecord::Formula {
                        value: FormulaValue::StringPending,
                        ..
                    }
                ) {
                    if sink.defers_string_formula(&cell) {
                        pending_formula = Some((
                            cell,
                            CellOccurrence {
                                stream_offset: frame_offset,
                                kind: frame.kind,
                                ordinal: 0,
                            },
                        ));
                    } else {
                        sink.accept(
                            &cell,
                            CellOccurrence {
                                stream_offset: frame_offset,
                                kind: frame.kind,
                                ordinal: 0,
                            },
                            &context,
                            &mut strings,
                        )?;
                    }
                } else {
                    sink.accept(
                        &cell,
                        CellOccurrence {
                            stream_offset: frame_offset,
                            kind: frame.kind,
                            ordinal: 0,
                        },
                        &context,
                        &mut strings,
                    )?;
                }
            },
            0x0201 | 0x0203 | 0x0204 | 0x00d6 | 0x0205 | 0x027E | 0x00FD => {
                let payload = scan.read_payload(&frame)?;
                owner.check_label_text(frame.kind, payload);
                if !wants_record(sink, payload) {
                    let measured = CellRecord::measure(frame.kind, payload, &owner.encoding)
                        .map_err(SourceBackedError::Parse)?;
                    sink.accept_measured(
                        &measured,
                        CellOccurrence {
                            stream_offset: frame_offset,
                            kind: frame.kind,
                            ordinal: 0,
                        },
                        &context,
                    )?;
                    continue;
                }
                let cell = CellRecord::parse(frame.kind, payload, &owner.encoding)
                    .map_err(SourceBackedError::Parse)?;
                sink.accept(
                    &cell,
                    CellOccurrence {
                        stream_offset: frame_offset,
                        kind: frame.kind,
                        ordinal: 0,
                    },
                    &context,
                    &mut strings,
                )?;
            },
            0x00BD => {
                let payload = scan.read_payload(&frame)?;
                let mut processing = Ok(());
                let mut ordinal = 0_u16;
                CellRecord::visit_mul_rk_measured(payload, |measured, value| {
                    if processing.is_ok() {
                        let current = ordinal;
                        let Some(next) = ordinal.checked_add(1) else {
                            processing = Err(SourceBackedError::InvalidData(
                                "MulRk cell ordinal overflows u16".into(),
                            ));
                            return;
                        };
                        ordinal = next;
                        let occurrence = CellOccurrence {
                            stream_offset: frame_offset,
                            kind: frame.kind,
                            ordinal: current,
                        };
                        if sink.wants(measured.row, measured.col) {
                            let cell = CellRecord::Rk {
                                row: measured.row,
                                col: measured.col,
                                xf_index: measured.xf_index,
                                value: crate::utils::rk_to_f64(value),
                            };
                            processing = sink.accept(&cell, occurrence, &context, &mut strings);
                        } else {
                            processing = sink.accept_measured(&measured, occurrence, &context);
                        }
                    }
                })
                .map_err(SourceBackedError::Parse)?;
                processing?;
            },
            0x00BE => {
                let payload = scan.read_payload(&frame)?;
                let mut processing = Ok(());
                let mut ordinal = 0_u16;
                CellRecord::visit_mul_blank_measured(payload, |measured| {
                    if processing.is_ok() {
                        let current = ordinal;
                        let Some(next) = ordinal.checked_add(1) else {
                            processing = Err(SourceBackedError::InvalidData(
                                "MulBlank cell ordinal overflows u16".into(),
                            ));
                            return;
                        };
                        ordinal = next;
                        let occurrence = CellOccurrence {
                            stream_offset: frame_offset,
                            kind: frame.kind,
                            ordinal: current,
                        };
                        if sink.wants(measured.row, measured.col) {
                            let cell = CellRecord::Blank {
                                row: measured.row,
                                col: measured.col,
                                xf_index: measured.xf_index,
                            };
                            processing = sink.accept(&cell, occurrence, &context, &mut strings);
                        } else {
                            processing = sink.accept_measured(&measured, occurrence, &context);
                        }
                    }
                })
                .map_err(SourceBackedError::Parse)?;
                processing?;
            },
            crate::list_object::FEAT_HDR11_RECORD_TYPE => {
                has_tables = true;
                scan.skip_payload(&frame)?;
            },
            crate::merged_cells::RECORD_TYPE
            | crate::hyperlinks::RECORD_TYPE
            | crate::hyperlinks::TOOLTIP_RECORD_TYPE => {
                scan.skip_payload(&frame)?;
                let first_offset = link_span.map_or(frame_offset, |span| span.0);
                link_span = Some((first_offset, scan.position));
            },
            _ => scan.skip_payload(&frame)?,
        }
    }
}

fn query_cell(
    owner: &Arc<SourceInner>,
    sheet_index: usize,
    row: u32,
    column: u32,
    execution: Option<&ExecutionContext>,
) -> Result<Option<SourceBackedCell>> {
    if let Some(context) = execution {
        context.check().map_err(SourceBackedError::from)?;
    }
    if row > u32::from(u16::MAX) || column > u32::from(u8::MAX) {
        owner.ensure_current()?;
        return Ok(None);
    }
    if let Some(index) = owner
        .query_cache
        .lookup(sheet_index, owner.expected_version)
    {
        // The replay publishes nothing, and each of its reads and its
        // trailing check observe the source, so a leading check would only
        // repeat them.
        return replay_indexed_cell(
            owner,
            sheet_index,
            &index,
            row as u16,
            column as u16,
            execution,
        );
    }
    // A scan updates the cache's miss state before it reads: check first.
    owner.ensure_current()?;
    let index_candidate = owner
        .query_cache
        .observe_miss(sheet_index)
        .then(|| owner.query_cache.begin_candidate(sheet_index, execution))
        .flatten();
    if index_candidate.is_some() {
        scan_target_cell::<true>(
            owner,
            sheet_index,
            row as u16,
            column as u16,
            execution,
            index_candidate,
        )
    } else {
        scan_target_cell::<false>(
            owner,
            sheet_index,
            row as u16,
            column as u16,
            execution,
            None,
        )
    }
}

// Separate specializations let ordinary scans discard all locator collection
// work, including per-occurrence optional-candidate tests.
fn scan_target_cell<'a, const COLLECT_INDEX: bool>(
    owner: &Arc<SourceInner>,
    sheet_index: usize,
    row: u16,
    column: u16,
    execution: Option<&'a ExecutionContext>,
    index: Option<IndexCandidate<'a>>,
) -> Result<Option<SourceBackedCell>> {
    let mut sink = TargetCell::<COLLECT_INDEX> {
        row,
        column,
        found: None,
        index,
    };
    scan_worksheet(owner, sheet_index, execution, &mut sink)?;
    if let Some(candidate) = sink.index.take() {
        let _ = candidate.publish(owner.expected_version);
    }
    Ok(sink.found)
}

/// Replays every occurrence for one coordinate from a previously published
/// worksheet index.  The index proves that the complete worksheet already
/// validated, but each selected frame is still parsed and decoded here so
/// target-specific XF, SST, and formula-STRING errors retain their original
/// precedence.
fn replay_indexed_cell(
    owner: &Arc<SourceInner>,
    sheet_index: usize,
    index: &WorksheetCellIndex,
    row: u16,
    column: u16,
    execution: Option<&ExecutionContext>,
) -> Result<Option<SourceBackedCell>> {
    if let Some(context) = execution {
        context.check().map_err(SourceBackedError::from)?;
    }
    let sheet = owner
        .sheets
        .get(sheet_index)
        .ok_or_else(|| SourceBackedError::WorksheetNotFound(sheet_index.to_string()))?;
    let refs = owner
        .workbook_path
        .iter()
        .map(String::as_str)
        .collect::<Vec<_>>();
    let mut strings = SharedStringResolver::new(owner, &refs);
    if let Some(checkpoint) = index.sst_chain_checkpoint.as_ref() {
        // CFB restores only a checkpoint from this reader; each resolve still
        // falls back cold for a foreign or backward position.
        strings.chain = owner.cfb.chain_hint_from_checkpoint(checkpoint);
    }
    let mut chain = index.chain_checkpoint.as_ref().map_or_else(
        || owner.cfb.chain_hint(),
        |checkpoint| owner.cfb.chain_hint_from_checkpoint(checkpoint),
    );
    let mut found = None;
    for slot in index.slots_for(row, column) {
        if let Some(context) = execution {
            context.check().map_err(SourceBackedError::from)?;
        }
        let mut cursor = owner
            .cfb
            .stream_cursor_at_hinted(&refs, slot.stream_offset, &mut chain)
            .map_err(SourceBackedError::from)?;
        if let Some(target) =
            replay_indexed_slot(owner, sheet.end, slot, &mut cursor, execution, &mut strings)?
        {
            found = Some(SourceBackedCell {
                sst: target.sst,
                formula: slot.kind == 0x0006,
                formula_text: target.formula,
                xf: slot.xf,
                row: u32::from(row),
                column: u32::from(column),
                value: target.value,
            });
        }
    }
    if let Some(context) = execution {
        context.check().map_err(SourceBackedError::from)?;
    }
    owner.ensure_current()?;
    Ok(found)
}

/// Reads and decodes one indexed occurrence.  A fresh cursor starts at the
/// retained BIFF frame offset; formula string results continue on that same
/// cursor so their CONTINUE grammar remains identical to the scan path.
fn replay_indexed_slot(
    owner: &SourceInner,
    upper_bound: u64,
    slot: &CellSlot,
    cursor: &mut SharedOleStreamCursor<'_>,
    execution: Option<&ExecutionContext>,
    strings: &mut SharedStringResolver<'_>,
) -> Result<Option<SelectedCell>> {
    let (kind, payload) = read_indexed_frame(cursor, upper_bound)?;
    let placeholder =
        kind == 0x0006 && crate::records::formula_has_recalculation_placeholder(&payload);
    if kind != slot.kind {
        return Err(SourceBackedError::InvalidData(
            "worksheet index frame kind changed".into(),
        ));
    }
    let mut record = match kind {
        0x00BD => replay_mul_rk_record(&payload, slot)?,
        0x00BE => replay_mul_blank_record(&payload, slot)?,
        0x0006 | 0x0201 | 0x0203 | 0x0204 | 0x00d6 | 0x0205 | 0x027E | 0x00FD => {
            let record = CellRecord::parse(kind, &payload, &owner.encoding)
                .map_err(SourceBackedError::Parse)?;
            owner.check_label_text(kind, &payload);
            if record.row() != slot.row
                || record.col() != slot.column
                || cell_xf_index(&record) != slot.xf
            {
                return Err(SourceBackedError::InvalidData(
                    "worksheet index cell locator changed".into(),
                ));
            }
            record
        },
        _ => {
            return Err(SourceBackedError::InvalidData(
                "worksheet index points to a non-cell frame".into(),
            ));
        },
    };

    let string_payload = if let CellRecord::Formula {
        value: FormulaValue::StringPending,
        ..
    } = &record
    {
        Some(loop {
            if let Some(context) = execution {
                context.check().map_err(SourceBackedError::from)?;
            }
            let (string_kind, string_payload) = read_indexed_frame(cursor, upper_bound)?;
            if string_kind == STRING {
                break string_payload;
            }
            if string_kind == EOF {
                if !string_payload.is_empty() {
                    return Err(SourceBackedError::InvalidData(
                        "BIFF worksheet EOF has a non-empty payload".into(),
                    ));
                }
                return Err(SourceBackedError::InvalidData(
                    "string-valued FORMULA lacks STRING result".into(),
                ));
            }
            if !matches!(string_kind, 0x0221 | 0x0236 | 0x04BC | 0x0091) {
                return Err(SourceBackedError::InvalidData(
                    "string-valued FORMULA is not followed by STRING".into(),
                ));
            }
        })
    } else if placeholder {
        // A recalculation placeholder takes a directly following STRING as
        // its cached result (`formula_has_recalculation_placeholder`), as the
        // worksheet scan and the eager reader do. The cursor is this slot's
        // own, so reading one frame past a placeholder without one is inert.
        if let Some(context) = execution {
            context.check().map_err(SourceBackedError::from)?;
        }
        let (next_kind, next_payload) = read_indexed_frame(cursor, upper_bound)?;
        (next_kind == STRING).then_some(next_payload)
    } else {
        None
    };
    if let Some(string_payload) = string_payload {
        let mut continues = Vec::new();
        let text = loop {
            match crate::utils::decode_string_record(&string_payload, &continues)
                .map_err(SourceBackedError::Parse)?
            {
                crate::utils::StringRecordDecode::Complete(text) => break text,
                crate::utils::StringRecordDecode::NeedContinue => {
                    if let Some(context) = execution {
                        context.check().map_err(SourceBackedError::from)?;
                    }
                    let (continue_kind, continue_payload) =
                        read_indexed_frame(cursor, upper_bound)?;
                    if continue_kind != CONTINUE {
                        return Err(SourceBackedError::InvalidData(
                            "FORMULA string result continuation is not CONTINUE".into(),
                        ));
                    }
                    if let Some(context) = execution {
                        context.check().map_err(SourceBackedError::from)?;
                    }
                    continues
                        .try_reserve(1)
                        .map_err(|_error| SourceBackedError::Allocation {
                            resource: "formula STRING continuations",
                            requested: 1,
                        })?;
                    continues.push(continue_payload);
                },
            }
        };
        if let CellRecord::Formula { value, .. } = &mut record {
            *value = FormulaValue::String(text);
        }
    }
    owner.check_cell_xf(&owner.formatting, cell_xf_index(&record), record.row());
    target_cell_value(&record, owner, execution, strings)
}

fn read_indexed_frame(
    cursor: &mut SharedOleStreamCursor<'_>,
    upper_bound: u64,
) -> Result<(u16, Vec<u8>)> {
    let offset = cursor.position();
    if offset.checked_add(4).is_none_or(|end| end > upper_bound) {
        return Err(SourceBackedError::InvalidData(
            "indexed worksheet frame header exceeds its boundary".into(),
        ));
    }
    let mut header = [0_u8; 4];
    // The payload read below fences the header as well; every error between
    // the two reads is fenced, so a changed source still wins.
    cursor
        .read_exact_deferred(&mut header)
        .map_err(SourceBackedError::from)?;
    let kind = u16::from_le_bytes([header[0], header[1]]);
    let payload_len = usize::from(u16::from_le_bytes([header[2], header[3]]));
    let payload = indexed_payload(offset, payload_len, upper_bound)
        .map_err(|error| fence_error(cursor, error))?;
    let mut payload = payload;
    cursor
        .read_exact(&mut payload)
        .map_err(SourceBackedError::from)?;
    Ok((kind, payload))
}

/// The zeroed buffer for an indexed frame's payload of `payload_len` bytes
/// whose header starts at `offset`, after checking it against the record
/// limit and `upper_bound`.
fn indexed_payload(offset: u64, payload_len: usize, upper_bound: u64) -> Result<Vec<u8>> {
    if payload_len > litchi_biff::MAX_RECORD_BYTES {
        return Err(SourceBackedError::ResourceLimit {
            resource: "BIFF record bytes",
            observed: payload_len as u64,
            maximum: litchi_biff::MAX_RECORD_BYTES as u64,
        });
    }
    let end = offset
        .checked_add(4)
        .and_then(|value| value.checked_add(payload_len as u64))
        .ok_or_else(|| {
            SourceBackedError::InvalidData("indexed worksheet frame overflows".into())
        })?;
    if end > upper_bound {
        return Err(SourceBackedError::InvalidData(
            "indexed worksheet frame exceeds its boundary".into(),
        ));
    }
    let mut payload = Vec::new();
    payload
        .try_reserve_exact(payload_len)
        .map_err(|_error| SourceBackedError::Allocation {
            resource: "indexed worksheet payload",
            requested: payload_len as u64,
        })?;
    payload.resize(payload_len, 0);
    Ok(payload)
}

/// `error`, unless the source changed since the cursor's last fenced read,
/// whose `SourceChanged` error wins.
fn fence_error(cursor: &SharedOleStreamCursor<'_>, error: SourceBackedError) -> SourceBackedError {
    match cursor.check_source() {
        Err(OleError::SourceChanged { expected, observed }) => {
            SourceBackedError::SourceChanged { expected, observed }
        },
        _ => error,
    }
}

fn replay_mul_rk_record(payload: &[u8], slot: &CellSlot) -> Result<CellRecord> {
    let mut found = None;
    let mut ordinal = 0_u16;
    CellRecord::visit_mul_rk_measured(payload, |measured, value| {
        let current = ordinal;
        ordinal = ordinal.saturating_add(1);
        if current == slot.ordinal {
            found = Some(CellRecord::Rk {
                row: measured.row,
                col: measured.col,
                xf_index: measured.xf_index,
                value: crate::utils::rk_to_f64(value),
            });
        }
    })
    .map_err(SourceBackedError::Parse)?;
    let record = found.ok_or_else(|| {
        SourceBackedError::InvalidData("worksheet index MulRk ordinal is out of range".into())
    })?;
    if record.row() != slot.row || record.col() != slot.column || cell_xf_index(&record) != slot.xf
    {
        return Err(SourceBackedError::InvalidData(
            "worksheet index MulRk locator changed".into(),
        ));
    }
    Ok(record)
}

fn replay_mul_blank_record(payload: &[u8], slot: &CellSlot) -> Result<CellRecord> {
    let mut found = None;
    let mut ordinal = 0_u16;
    CellRecord::visit_mul_blank_measured(payload, |measured| {
        let current = ordinal;
        ordinal = ordinal.saturating_add(1);
        if current == slot.ordinal {
            found = Some(CellRecord::Blank {
                row: measured.row,
                col: measured.col,
                xf_index: measured.xf_index,
            });
        }
    })
    .map_err(SourceBackedError::Parse)?;
    let record = found.ok_or_else(|| {
        SourceBackedError::InvalidData("worksheet index MulBlank ordinal is out of range".into())
    })?;
    if record.row() != slot.row || record.col() != slot.column || cell_xf_index(&record) != slot.xf
    {
        return Err(SourceBackedError::InvalidData(
            "worksheet index MulBlank locator changed".into(),
        ));
    }
    Ok(record)
}

/// Walks one worksheet once and reports every stored cell in stream order.
fn visit_worksheet_cells<F>(
    owner: &Arc<SourceInner>,
    sheet_index: usize,
    execution: Option<&ExecutionContext>,
    formulas: crate::formula::StreamRenderer,
    visitor: F,
) -> Result<()>
where
    F: FnMut(SourceBackedCell) -> Result<()>,
{
    if let Some(context) = execution {
        context.check().map_err(SourceBackedError::from)?;
    }
    owner.ensure_current()?;
    let mut sink = VisitCells { visitor, formulas };
    scan_worksheet(owner, sheet_index, execution, &mut sink)
}

fn finish_scan(owner: &SourceInner, execution: Option<&ExecutionContext>) -> Result<()> {
    if let Some(context) = execution {
        context.check().map_err(SourceBackedError::from)?;
    }
    owner.ensure_current()
}

/// Upper bound on the bytes one shared-string resolver retains.
///
/// A resolver holds the workbook's **whole** string table or none of it, so
/// this is at once the ceiling on one resolver's window and the largest table
/// the window applies to. 256 KiB covers every string table in this
/// repository's XLS corpus -- 108 fixtures carry one, in 61 distinct sizes from
/// 8 bytes to the 225,003 of `54016.xls`, with `WithCustomViews.xls` next at
/// 101,121 and every other fixture at 24,270 or less. A workbook whose table is
/// larger resolves exactly as it did before this window existed.
///
/// It is not a new class of retention. The open already holds the whole
/// workbook-globals substream -- this table inside it -- in one buffer while it
/// builds the entry table, under the `max_global_bytes` ceiling, which is
/// 128 MiB by default and can only be larger than the table it contains. What
/// this window adds is a transient copy of a strict subset of that, for the
/// life of one scan, taken only by a scan that has shown it is walking the
/// table. The rule that the owner retains locators and not text is untouched:
/// nothing here outlives the resolver.
const SHARED_STRING_MAX_WINDOW_BYTES: u64 = 256 * 1024;

/// The `resource` a refused window reservation names.
///
/// Matched as well as reported: [`SharedStringResolver::table`] swallows this
/// one refusal and only this one, so it has to be a value both places name.
const SHARED_STRING_WINDOW_RESOURCE: &str = "retained SST window";

/// Resolves one scan takes entry by entry before it reads the string table.
///
/// A selected-cell query resolves one shared string and a two-cell query two,
/// so no query pays for a window it cannot amortize and the read sets of the
/// small operations are unchanged to the byte. A scan that asks for a ninth
/// string is walking the table, and reads it once.
const SHARED_STRING_WINDOW_RESOLVES: usize = 8;

/// The per-scan state `resolve_shared_string` would otherwise rebuild on every
/// string cell.
///
/// One sheet scan resolves one shared string per `LabelSst` -- 658 times on
/// `ConditionalFormattingSamples.xls`, 16,055 times on `54016.xls` -- and each
/// of those calls was rebuilding the workbook stream path into a fresh `Vec`
/// and walking the `Workbook` allocation chain from its **first** sector to
/// reach the string table. Both are per-scan constants, so both live here.
///
/// The chain position is dedicated to the SST region and is deliberately
/// **not** shared with the worksheet scan's own cursor. A hint retains one
/// position, and the worksheet cursor sits permanently past the string table:
/// one hint serving both would be discarded as a backward step by every
/// resolve and again by every sheet, and would save nothing on either path.
///
/// # The window
///
/// The hint removed the chain walk but not the read. What remained was
/// measured: `54016.xls`'s whole-sheet walk resolves 16,055 shared strings and
/// takes 16,105 positional reads past its open, one fresh cursor and one read
/// per string -- 6,214 of them three bytes long, jumping backwards 4,444 times
/// -- which no read-ahead inside the cursor can serve, because no second read
/// ever reaches the same cursor.
///
/// The window here is **all or nothing**: the resolver retains the table's
/// whole source extent or reads every entry exactly as it did before. That is a
/// measurement, not a preference. A sliding window over the same accesses was
/// implemented and thrown away: the entry order has almost no spatial locality,
/// so on `54016.xls`'s walk a 64 KiB sliding window cut 16,055 reads to 5,539
/// while taking **341,656,514 bytes** of them, and a 4 KiB one took 34,540,295.
/// Reading the
/// table once costs 225,003 bytes and **one** read, which is fewer bytes than
/// the 323,234 the per-entry path reads as well as 16,054 fewer reads, because
/// the walk resolves 16,055 strings out of 7,893 distinct entries and reads the
/// repeated ones again every time.
struct SharedStringResolver<'a> {
    /// The workbook stream path, borrowed for the whole scan.
    path: &'a [&'a str],
    /// Allocation-chain position of the last resolved entry. Empty before the
    /// first resolve; a hint that does not apply is ignored by the reader,
    /// which then walks from the stream's first sector exactly as before.
    chain: StreamChainHint<'a>,
    /// The string table's source extent -- its first offset and its length --
    /// when it fits one window. `None` when the workbook has no string table,
    /// when the segment table does not describe a bounded range, or when the
    /// table is larger than the ceiling; in all three cases every resolve reads
    /// its own bytes exactly as it did before.
    region: Option<(u64, usize)>,
    /// The table's bytes once read, and empty until then. At most
    /// [`SHARED_STRING_MAX_WINDOW_BYTES`], allocated at most once, and released
    /// with the resolver when the scan ends.
    window: Vec<u8>,
    /// Resolves this scan has taken while the window was empty. It stops
    /// moving once the table is retained, because nothing consults it then.
    resolves: usize,
}

impl<'a> SharedStringResolver<'a> {
    fn new(owner: &'a SourceInner, path: &'a [&'a str]) -> Self {
        Self {
            path,
            chain: owner.cfb.chain_hint(),
            region: sst_region(
                &owner.sst,
                owner.workbook_stream_len,
                SHARED_STRING_MAX_WINDOW_BYTES,
            ),
            window: Vec::new(),
            resolves: 0,
        }
    }

    /// Returns the string table's bytes, reading it once when this scan has
    /// shown it is walking the table.
    ///
    /// Called exactly once per resolve, which is what makes the resolve count
    /// it keeps the scan's own. `owner` must be the `SourceInner` the resolver
    /// was created from: `region` is a pair of offsets into **that** file's
    /// workbook stream and means nothing against another.
    ///
    /// A fill that fails gives the window up for the rest of the scan, and the
    /// two kinds of failure part company there.
    ///
    /// An allocator that cannot hand out the table must not make an operation
    /// fail that would have completed without the window, so that one refusal
    /// -- and only that one -- is swallowed and the resolve reads its own entry
    /// as it always did. Nothing is lost by it: the refusal is new in this
    /// change, so swallowing it restores exactly what the workbook did before
    /// the window existed, and the per-entry path asks the allocator for the
    /// entry's own bytes instead of the whole table's.
    ///
    /// Every other failure -- a mutation, a chain fault, a short read -- is this
    /// resolve's own and is reported. It ends the scan, so the window it gives
    /// up is not consulted again.
    fn table(&mut self, owner: &SourceInner) -> Result<Option<&[u8]>> {
        let Some((start, len)) = self.region else {
            return Ok(None);
        };
        if self.window.is_empty() {
            self.resolves = self.resolves.saturating_add(1);
            if self.resolves <= SHARED_STRING_WINDOW_RESOLVES {
                return Ok(None);
            }
            if let Err(error) = self.fill(owner, start, len) {
                self.region = None;
                self.window = Vec::new();
                return match error {
                    SourceBackedError::Allocation {
                        resource: SHARED_STRING_WINDOW_RESOURCE,
                        ..
                    } => Ok(None),
                    other => Err(other),
                };
            }
        }
        Ok(Some(&self.window))
    }

    /// Reads the whole string table with one `read_exact`.
    ///
    /// The read is a `SharedOleStreamCursor::read_exact`, so its trailing
    /// fence runs on it and the rule -- one source observation per read --
    /// holds with this fill as that read. A fill that fails leaves the window
    /// empty, so the next resolve reads and observes again rather than
    /// serving bytes that were never completely read.
    fn fill(&mut self, owner: &SourceInner, start: u64, len: usize) -> Result<()> {
        self.window
            .try_reserve_exact(len)
            .map_err(|_error| SourceBackedError::Allocation {
                resource: SHARED_STRING_WINDOW_RESOURCE,
                requested: len as u64,
            })?;
        self.window.resize(len, 0);
        let filled = (|| -> std::result::Result<(), OleError> {
            let mut cursor =
                owner
                    .cfb
                    .stream_cursor_at_hinted(self.path, start, &mut self.chain)?;
            cursor.read_exact(&mut self.window)
        })();
        if let Err(error) = filled {
            self.window.clear();
            return Err(SourceBackedError::from(error));
        }
        Ok(())
    }
}

/// The source extent of the string table the open framed, when it fits
/// `ceiling`: the first byte of the `SST` record's payload through the last
/// byte of the last `Continue` payload.
///
/// Every byte between those two is a byte of that one record group -- the
/// payloads and the four-byte `Continue` headers between them -- and the open's
/// own scan read all of them to build the entry table. Clamping the window to
/// this range is therefore what makes it unable to read a byte the open did not
/// already read, and the second clamp, to the declared workbook stream length,
/// makes "never past the declared stream" structural here rather than inherited
/// from the cursor's own bounds check.
fn sst_region(sst: &SharedStringSstScan, stream_len: u64, ceiling: u64) -> Option<(u64, usize)> {
    let mut start = u64::MAX;
    let mut end = 0_u64;
    for segment in &sst.segments {
        let segment_end = segment.source_offset.checked_add(segment.len as u64)?;
        start = start.min(segment.source_offset);
        end = end.max(segment_end);
    }
    // A table that does not fit entirely inside the declared stream disables the
    // window rather than being clamped to it: a shortened region could put a
    // late entry outside the retained bytes, and the per-entry path would report
    // that the same way it always has. The record walk that built the segment
    // table cannot produce one, so this is a fence, not a case.
    if end > stream_len {
        return None;
    }
    let len = end
        .checked_sub(start)
        .filter(|len| *len > 0 && *len <= ceiling)?;
    Some((start, usize::try_from(len).ok()?))
}

/// Locates the segment holding `logical`, or reports the locator that does not
/// land in one.
///
/// The `logical_offset` column is non-decreasing by construction -- the scan
/// builds it by accumulating payload lengths in stream order -- so a binary
/// search finds the same segment the linear walk found, in `O(log n)` rather
/// than `O(n)` per resolve. `partition_point` returns the index past the last
/// segment starting at or before `logical`, which is the right one even when an
/// empty `Continue` payload leaves two segments sharing a start.
///
/// The `checked_add` reproduces the walk's `SST segment span overflow` refusal
/// for the located segment. It is unreachable from any input: the scan builds
/// `logical_offset` with its own `checked_add` and refuses `SST payload length
/// overflow` first.
fn locate_sst_segment(segments: &[SharedStringSstSegment], logical: usize) -> Result<usize> {
    let outside =
        || SourceBackedError::InvalidData("SST entry locator is outside its segments".to_owned());
    let index = segments
        .partition_point(|segment| segment.logical_offset <= logical)
        .checked_sub(1)
        .ok_or_else(outside)?;
    let segment = &segments[index];
    if logical >= segment.logical_offset && logical < sst_segment_end(segment)? {
        Ok(index)
    } else {
        Err(outside())
    }
}

/// The end of `segment` in the logical coordinates a locator records.
fn sst_segment_end(segment: &SharedStringSstSegment) -> Result<usize> {
    segment
        .logical_offset
        .checked_add(segment.len)
        .ok_or_else(|| SourceBackedError::InvalidData("SST segment span overflow".into()))
}

/// The source offset of the logical position `logical` inside `segment`.
fn sst_source_offset(segment: &SharedStringSstSegment, logical: usize) -> Result<u64> {
    segment
        .source_offset
        .checked_add((logical - segment.logical_offset) as u64)
        .ok_or_else(|| SourceBackedError::InvalidData("SST source offset overflow".into()))
}

/// The part of one entry that lies in one segment, as a slice of the retained
/// table, or `None` when the entry does not reach into that segment.
fn sst_table_piece<'t>(
    table: &'t [u8],
    table_start: u64,
    segment: &SharedStringSstSegment,
    location: SharedStringEntryLocation,
) -> Result<Option<&'t [u8]>> {
    let start = location.start.max(segment.logical_offset);
    let end = location.end.min(sst_segment_end(segment)?);
    if start >= end {
        return Ok(None);
    }
    let outside = || {
        SourceBackedError::InvalidData("SST entry lies outside the retained string table".into())
    };
    // `checked_sub`, not `saturating_sub`: saturating would index byte zero of
    // the table and hand the parser a plausible wrong slice. `table_start` is
    // the least `source_offset` in the segment table, so this cannot subtract
    // below zero from any segment the locator reaches.
    let offset = sst_source_offset(segment, start)?
        .checked_sub(table_start)
        .ok_or_else(outside)?;
    let offset = usize::try_from(offset).map_err(|_error| {
        SourceBackedError::InvalidData("SST entry offset does not fit usize".into())
    })?;
    table
        .get(offset..offset.checked_add(end - start).ok_or_else(outside)?)
        .map(Some)
        .ok_or_else(outside)
}

/// Decodes one entry out of the retained string table.
///
/// The slices handed to the parser are the same slices, in the same order, that
/// the per-entry path copies into fresh `Vec`s, so the `Continue` boundaries the
/// BIFF8 string grammar depends on are preserved exactly. An entry inside one
/// `Continue` payload -- every entry that does not straddle a record boundary --
/// is decoded with no allocation at all.
fn decode_entry_from_table(
    table: &[u8],
    table_start: u64,
    segments: &[SharedStringSstSegment],
    first_segment: usize,
    last_segment: usize,
    location: SharedStringEntryLocation,
    execution: Option<&ExecutionContext>,
) -> Result<litchi_core::sheet::CellValue> {
    if first_segment == last_segment {
        if let Some(context) = execution {
            context.check().map_err(SourceBackedError::from)?;
        }
        let Some(piece) = sst_table_piece(table, table_start, &segments[first_segment], location)?
        else {
            return Err(SourceBackedError::InvalidData(
                "SST entry locator has an empty span".to_owned(),
            ));
        };
        return finish_shared_string(decode_shared_string_entry(std::slice::from_ref(&piece)));
    }

    let span = last_segment - first_segment + 1;
    let mut slices = Vec::<&[u8]>::new();
    slices
        .try_reserve_exact(span)
        .map_err(|_error| SourceBackedError::Allocation {
            resource: "selected SST parser segments",
            requested: span as u64,
        })?;
    for segment in &segments[first_segment..=last_segment] {
        let start = location.start.max(segment.logical_offset);
        if start >= location.end.min(sst_segment_end(segment)?) {
            continue;
        }
        // Taken before the piece is located, so both branches of this function
        // and the per-entry path all observe cancellation at the same point of
        // the same sequence.
        if let Some(context) = execution {
            context.check().map_err(SourceBackedError::from)?;
        }
        let Some(piece) = sst_table_piece(table, table_start, segment, location)? else {
            continue;
        };
        slices.push(piece);
    }
    finish_shared_string(decode_shared_string_entry(&slices))
}

fn finish_shared_string(
    decoded: std::result::Result<String, SharedStringScanError>,
) -> Result<litchi_core::sheet::CellValue> {
    match decoded {
        Ok(value) => Ok(litchi_core::sheet::CellValue::String(value)),
        Err(error) => Err(map_shared_string_error(error)),
    }
}

/// Resolves one shared string, refusing a mutation over any other failure.
///
/// Every byte this returns is read through `SharedOleStreamCursor::read_exact`,
/// which observes the source after each read, so the value is already bracketed
/// by the observation the scan took before it and by that trailing observation.
/// The resolver therefore takes no observation of its own on the path that
/// succeeds. It keeps one on the path that fails, where the observation is not
/// redundant but decisive: precedence makes a stale source outrank the locator,
/// allocation, chain and decode errors a mutation can provoke. As in
/// `SharedOleFile::finish_stream_range`, only a `SourceChanged` refusal
/// displaces the original error; an observation that cannot be taken at all
/// leaves the original error in place.
///
/// A resolve served from the retained table takes no read, so it takes no
/// observation either. That moves the point at which a mutation is reported
/// from the resolve after it to the **fill** after it, exactly as it moved for
/// the validation walk, and it is bounded the same way: every operation built
/// on `scan_worksheet` ends with `SourceInner::ensure_current`, and
/// `SourceBackedWorkbook::text` ends with one too, so a mutation anywhere
/// inside a walk is still refused with the same typed error before any result
/// reaches a caller. One resolve is never assembled from two reads, because the
/// table is read whole or not at all.
fn resolve_shared_string(
    owner: &SourceInner,
    string_index: u32,
    execution: Option<&ExecutionContext>,
    strings: &mut SharedStringResolver<'_>,
) -> Result<litchi_core::sheet::CellValue> {
    match resolve_shared_string_inner(owner, string_index, execution, strings) {
        Ok(value) => Ok(value),
        Err(original) => match owner.ensure_current() {
            Err(changed @ SourceBackedError::SourceChanged { .. }) => Err(changed),
            _ => Err(original),
        },
    }
}

fn resolve_shared_string_inner(
    owner: &SourceInner,
    string_index: u32,
    execution: Option<&ExecutionContext>,
    strings: &mut SharedStringResolver<'_>,
) -> Result<litchi_core::sheet::CellValue> {
    if owner.sst.segments.is_empty() {
        return Ok(litchi_core::sheet::CellValue::Error(
            "SST not available".to_owned(),
        ));
    }
    let Some(index) = usize::try_from(string_index).ok() else {
        return Ok(litchi_core::sheet::CellValue::Error(format!(
            "Invalid SST index: {string_index} (max: {})",
            owner.sst.entries.len()
        )));
    };
    let Some(location) = owner.sst.entries.get(index).copied() else {
        return Ok(litchi_core::sheet::CellValue::Error(format!(
            "Invalid SST index: {string_index} (max: {})",
            owner.sst.entries.len()
        )));
    };
    if location.start >= location.end {
        return Err(SourceBackedError::InvalidData(
            "SST entry locator has an empty span".to_owned(),
        ));
    }

    if let Some(context) = execution {
        context.check().map_err(SourceBackedError::from)?;
    }

    let segments = owner.sst.segments.as_slice();
    let first_segment = locate_sst_segment(segments, location.start)?;
    // The last segment the entry reaches into is the last one that starts
    // before the entry ends, which is where the walk below stops.
    let last_segment = segments
        .partition_point(|segment| segment.logical_offset < location.end)
        .saturating_sub(1)
        .max(first_segment);
    // Computed on both paths although only the per-entry one reads it: it is
    // where `SST source offset overflow` is reported, and the windowed path
    // must report it at the same point in the sequence.
    let first_offset = sst_source_offset(&segments[first_segment], location.start)?;

    let table_start = strings.region.map_or(0, |(start, _len)| start);
    let served = strings.table(owner)?.map(|table| {
        decode_entry_from_table(
            table,
            table_start,
            segments,
            first_segment,
            last_segment,
            location,
            execution,
        )
    });
    if let Some(value) = served {
        return value;
    }

    let mut cursor = owner
        .cfb
        .stream_cursor_at_hinted(strings.path, first_offset, &mut strings.chain)
        .map_err(SourceBackedError::from)?;
    let span = last_segment - first_segment + 1;
    let mut chunks = Vec::<Vec<u8>>::new();
    chunks
        .try_reserve_exact(span)
        .map_err(|_error| SourceBackedError::Allocation {
            resource: "selected SST chunks",
            requested: span as u64,
        })?;

    for segment in &segments[first_segment..=last_segment] {
        let start = location.start.max(segment.logical_offset);
        let end = location.end.min(sst_segment_end(segment)?);
        if start >= end {
            continue;
        }
        if let Some(context) = execution {
            context.check().map_err(SourceBackedError::from)?;
        }
        let source_offset = sst_source_offset(segment, start)?;
        cursor
            .skip_to(source_offset)
            .map_err(SourceBackedError::from)?;
        let length = end - start;
        let mut chunk = Vec::new();
        chunk
            .try_reserve_exact(length)
            .map_err(|_error| SourceBackedError::Allocation {
                resource: "selected SST entry",
                requested: length as u64,
            })?;
        chunk.resize(length, 0);
        cursor
            .read_exact(&mut chunk)
            .map_err(SourceBackedError::from)?;
        chunks.push(chunk);
    }

    let mut slices = Vec::new();
    slices
        .try_reserve_exact(chunks.len())
        .map_err(|_error| SourceBackedError::Allocation {
            resource: "selected SST parser segments",
            requested: chunks.len() as u64,
        })?;
    for chunk in &chunks {
        slices.push(chunk.as_slice());
    }
    finish_shared_string(decode_shared_string_entry(&slices))
}

fn decode_source_cell(
    record: &CellRecord,
    owner: &SourceInner,
    formatting: &Formatting,
    execution: Option<&ExecutionContext>,
    strings: &mut SharedStringResolver<'_>,
) -> Result<Option<(u16, u16, litchi_core::sheet::CellValue)>> {
    owner.check_cell_xf(formatting, cell_xf_index(record), record.row());
    let value = if let CellRecord::LabelSst { sst_index, .. } = record {
        if owner.sst.segments.is_empty() {
            litchi_core::sheet::CellValue::Error(format!("Invalid SST index: {sst_index} (max: 0)"))
        } else {
            resolve_shared_string(owner, *sst_index, execution, strings)?
        }
    } else {
        value_from_record(record, Some(formatting)).expect("non-SST cell has a scalar value")
    };
    Ok(Some((record.row(), record.col(), value)))
}

fn collect_source_cell(
    record: &CellRecord,
    owner: &SourceInner,
    collected: &mut SourceTextSheet,
    execution: Option<&ExecutionContext>,
    cell_budget: &mut TextCellBudget,
    strings: &mut SharedStringResolver<'_>,
) -> Result<()> {
    if let Some((row, column, value)) =
        decode_source_cell(record, owner, &owner.formatting, execution, strings)?
    {
        collected.insert(row, column, value, owner.limits, cell_budget)?;
    }
    Ok(())
}

fn cell_xf_index(record: &CellRecord) -> u16 {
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

fn map_shared_string_error(error: SharedStringScanError) -> SourceBackedError {
    match error {
        SharedStringScanError::Biff(error) => SourceBackedError::Parse(error),
        SharedStringScanError::Invalid(message) => {
            SourceBackedError::Parse(Error::InvalidData(message))
        },
        SharedStringScanError::Allocation {
            resource,
            requested,
        } => SourceBackedError::Allocation {
            resource,
            requested: requested as u64,
        },
    }
}

fn map_biff_error(error: litchi_biff::Error) -> SourceBackedError {
    match error {
        litchi_biff::Error::LimitExceeded {
            resource,
            observed,
            maximum,
        } => SourceBackedError::ResourceLimit {
            resource: match resource {
                litchi_biff::Resource::InputBytes => "worksheet scan bytes",
                litchi_biff::Resource::RecordCount => "worksheet scan records",
                _ => "BIFF records",
            },
            observed,
            maximum,
        },
        other => SourceBackedError::Parse(Error::from(other)),
    }
}

#[cfg(test)]
mod tests {
    #![allow(
        clippy::expect_used,
        clippy::unwrap_used,
        reason = "test assertions panic by design"
    )]

    use super::*;
    use std::io;
    use std::sync::Mutex;
    mod root_settings;

    /// A positional source that records every read range and every
    /// source-version observation, so two legs can be compared for I/O
    /// identity rather than only for the bytes they produce.
    #[derive(Debug)]
    struct RecordingSource {
        bytes: Vec<u8>,
        ranges: Mutex<Vec<(u64, usize)>>,
        versions: Mutex<usize>,
    }

    impl RecordingSource {
        fn new(bytes: Vec<u8>) -> Self {
            Self {
                bytes,
                ranges: Mutex::new(Vec::new()),
                versions: Mutex::new(0),
            }
        }

        fn take(&self) -> (Vec<(u64, usize)>, usize) {
            let ranges = std::mem::take(&mut *self.ranges.lock().unwrap());
            let versions = std::mem::replace(&mut *self.versions.lock().unwrap(), 0);
            (ranges, versions)
        }
    }

    impl ReadAt for RecordingSource {
        fn len(&self) -> io::Result<u64> {
            Ok(self.bytes.len() as u64)
        }

        fn read_at(&self, offset: u64, output: &mut [u8]) -> io::Result<usize> {
            let Ok(start) = usize::try_from(offset) else {
                return Ok(0);
            };
            if start >= self.bytes.len() || output.is_empty() {
                return Ok(0);
            }
            let count = output.len().min(self.bytes.len() - start);
            output[..count].copy_from_slice(&self.bytes[start..start + count]);
            self.ranges.lock().unwrap().push((offset, count));
            Ok(count)
        }

        fn version(&self) -> io::Result<SourceVersion> {
            *self.versions.lock().unwrap() += 1;
            Ok(SourceVersion::new(0x584c_535f_4755_524d, 0))
        }
    }

    fn erased(source: &Arc<RecordingSource>) -> Arc<dyn ReadAt> {
        let source: Arc<RecordingSource> = Arc::clone(source);
        source
    }

    fn ole_fixture(name: &str) -> Vec<u8> {
        std::fs::read(
            std::path::PathBuf::from(env!("CARGO_MANIFEST_DIR"))
                .join("../../test-data/ole/xls")
                .join(name),
        )
        .unwrap()
    }

    #[test]
    fn cursor_framing_bounds_optional_hyperlink_reads() {
        for (fixture, count) in [("Simple.xls", 0), ("HyperlinksOnManySheets.xls", 2)] {
            let source = Arc::new(RecordingSource::new(ole_fixture(fixture)));
            let book = SourceBackedWorkbook::from_read_at(erased(&source)).unwrap();
            let sheet = book.worksheet_by_index(0).unwrap().unwrap();
            let mut direct = Vec::new();
            sheet
                .visit_cell_hyperlinks(|link| direct.push(link.clone()))
                .unwrap();
            assert_eq!(direct.len(), count);
            let _cursor = sheet.cell_cursor().unwrap();
            let _ = source.take();
            let mut indexed = Vec::new();
            sheet
                .visit_cell_hyperlinks(|link| indexed.push(link.clone()))
                .unwrap();
            assert_eq!(indexed, direct);
            let (reads, versions) = source.take();
            assert!(versions > 0);
            let bytes = reads.iter().map(|(_, len)| len).sum::<usize>();
            if count == 0 {
                assert_eq!(bytes, 0);
            } else {
                assert!(bytes < 4096, "{reads:?}");
            }
        }
    }

    #[test]
    fn selected_cell_lookup_bounds_hyperlink_reads_without_a_cursor() {
        let source = Arc::new(RecordingSource::new(ole_fixture(
            "HyperlinksOnManySheets.xls",
        )));
        let book = SourceBackedWorkbook::from_read_at(erased(&source)).unwrap();
        let sheet = book.worksheet_by_index(0).unwrap().unwrap();
        let first = &book.inner.sheets[0];
        assert!(first.link_span.get().is_none());

        // A miss, a hit while building the index, then an indexed read.
        // None of these should require a cursor validation pass.
        for (row, col) in [(65535, 255), (4, 0), (8, 0)] {
            let _ = book.cell_by_index(0, row, col).unwrap();
            let (start, end) = first.link_span.get().copied().flatten().unwrap();
            assert!(first.start < start && end < first.end);
            let _ = source.take();
            let mut rows = Vec::new();
            sheet
                .visit_cell_hyperlinks(|link| rows.push(link.range().first_row()))
                .unwrap();
            assert_eq!(rows, [4, 8]);
            let (reads, versions) = source.take();
            assert!(versions > 0);
            let bytes = reads.iter().map(|(_, len)| *len as u64).sum::<u64>();
            assert!(bytes <= end - start, "{reads:?} for {start}..{end}");
        }
        assert!(
            book.inner
                .query_cache
                .lookup(0, book.inner.expected_version)
                .is_some()
        );
        assert!(book.inner.cursor_checks[0].get().is_none());
        assert!(book.inner.sheets[1].link_span.get().is_none());
    }

    #[test]
    fn selected_cell_on_a_link_free_sheet_needs_no_second_payload_read() {
        let source = Arc::new(RecordingSource::new(ole_fixture("Simple.xls")));
        let book = SourceBackedWorkbook::from_read_at(erased(&source)).unwrap();
        let sheet = book.worksheet_by_index(0).unwrap().unwrap();
        let _ = sheet.cell(0, 0).unwrap();
        let _ = source.take();
        sheet
            .visit_cell_hyperlinks(|_| panic!("unexpected hyperlink"))
            .unwrap();
        let (reads, versions) = source.take();
        assert!(reads.is_empty(), "{reads:?}");
        assert!(versions > 0);
    }

    #[test]
    fn selected_cell_link_span_includes_the_final_tooltip() {
        let bytes = include_bytes!(
            "../../../../test-data/microsoft-office/excel/excel-interaction-print.xls"
        );
        let source = Arc::new(RecordingSource::new(bytes.to_vec()));
        let book = SourceBackedWorkbook::from_read_at(erased(&source)).unwrap();
        let sheet = book.worksheet_by_index(0).unwrap().unwrap();
        let _ = sheet.cell(9, 0).unwrap();
        let mut links = Vec::new();
        sheet
            .visit_cell_hyperlinks(|link| links.push(link.clone()))
            .unwrap();
        assert_eq!(links.len(), 1);
        assert_eq!(links[0].range().first_row(), 9);
        assert_eq!(links[0].tooltip(), Some("Native hyperlink screen tip 002"));
    }

    #[test]
    fn incomplete_worksheet_scan_cannot_publish_an_empty_link_span() {
        let source = Arc::new(RecordingSource::new(ole_fixture(
            "HyperlinksOnManySheets.xls",
        )));
        let limits = SourceBackedLimits::default().with_max_worksheet_scan_records(1);
        let book = SourceBackedWorkbook::from_read_at_with_options(
            erased(&source),
            SourceBackedOptions::new().limits(limits),
        )
        .unwrap();
        let sheet = book.worksheet_by_index(0).unwrap().unwrap();
        assert!(matches!(
            sheet.cell(0, 0),
            Err(SourceBackedError::ResourceLimit { .. })
        ));
        assert!(book.inner.sheets[0].link_span.get().is_none());
        assert!(matches!(
            sheet.visit_cell_hyperlinks(|_| {}),
            Err(SourceBackedError::ResourceLimit { .. })
        ));
    }

    /// The fill schedule below is issued twice over the same file: once
    /// through `GlobalsBuffer`, which carries one chain hint across all of its
    /// fills, and once through plain `SharedOleFile::read_stream_range`, which
    /// walks the chain from the stream's first sector on every call. The two
    /// legs must be indistinguishable from outside the reader.
    const FILL_SCHEDULE: [(u64, bool); 7] = [
        (4, true),
        (24, true),
        (60, true),
        (512, false),
        (4_096, false),
        (12_000, false),
        (30_000, false),
    ];

    #[test]
    fn the_globals_scan_reads_identically_with_and_without_its_chain_hint() {
        let bytes = ole_fixture("SimpleWithImages-mac.xls");
        let source = Arc::new(RecordingSource::new(bytes));
        let cfb = SharedOleFile::open(erased(&source), SharedOleFileLimits::default()).unwrap();
        let stream_len = cfb.stream_len(&["Workbook"]).unwrap();
        assert!(
            stream_len > FILL_SCHEDULE.last().unwrap().0,
            "the fixture must be long enough to need every fill"
        );
        let refs = ["Workbook"];

        let mut globals = GlobalsBuffer::new(&cfb, &refs, stream_len, u64::MAX);
        let _ = source.take();
        for (need, exact) in FILL_SCHEDULE {
            globals.ensure(need, exact).unwrap();
        }
        let (hinted_ranges, hinted_versions) = source.take();
        let hinted_bytes = globals.bytes.clone();
        let filled = globals.filled;

        let plain_source = Arc::new(RecordingSource::new(source.bytes.clone()));
        let plain_cfb =
            SharedOleFile::open(erased(&plain_source), SharedOleFileLimits::default()).unwrap();
        let mut plain_bytes = vec![0u8; usize::try_from(filled).unwrap()];
        let _ = plain_source.take();
        for (start, end) in fill_extents(&globals_extents(stream_len)) {
            let (start, end) = (
                usize::try_from(start).unwrap(),
                usize::try_from(end).unwrap(),
            );
            plain_cfb
                .read_stream_range(&refs, start as u64, &mut plain_bytes[start..end])
                .unwrap();
        }
        let (plain_ranges, plain_versions) = plain_source.take();

        assert_eq!(hinted_bytes, plain_bytes, "payload bytes differ");
        assert_eq!(hinted_ranges, plain_ranges, "positional reads differ");
        assert_eq!(
            hinted_versions, plain_versions,
            "source-version observations differ"
        );
        assert!(
            hinted_ranges.len() >= FILL_SCHEDULE.len(),
            "the schedule must actually reach the source"
        );
    }

    /// Recomputes the `[filled, end)` extents `GlobalsBuffer` produces for
    /// `FILL_SCHEDULE`, independently of the buffer itself, so the comparison
    /// leg shares no code with the leg under test.
    fn globals_extents(stream_len: u64) -> Vec<u64> {
        let mut ends = Vec::new();
        let mut filled = 0u64;
        let mut window = GLOBALS_FIRST_WINDOW_BYTES;
        for (need, exact) in FILL_SCHEDULE {
            if need <= filled {
                continue;
            }
            let end = if exact {
                need
            } else {
                let end = need
                    .max(filled.saturating_add(window))
                    .min(stream_len.max(need));
                window = window.saturating_mul(2).min(GLOBALS_MAX_WINDOW_BYTES);
                end
            };
            ends.push(end);
            filled = end;
        }
        ends
    }

    fn fill_extents(ends: &[u64]) -> Vec<(u64, u64)> {
        let mut extents = Vec::new();
        let mut start = 0u64;
        for &end in ends {
            extents.push((start, end));
            start = end;
        }
        extents
    }

    #[test]
    fn limits_are_finite_by_default() {
        let limits = SourceBackedLimits::default();
        assert!(limits.max_input_bytes > 0);
        assert!(limits.max_global_bytes > 0);
        assert!(limits.max_worksheet_scan_bytes > 0);
    }

    fn sst_scan(segments: &[(u64, usize, usize)]) -> SharedStringSstScan {
        SharedStringSstScan {
            segments: segments
                .iter()
                .map(
                    |(source_offset, logical_offset, len)| SharedStringSstSegment {
                        source_offset: *source_offset,
                        logical_offset: *logical_offset,
                        len: *len,
                    },
                )
                .collect(),
            ..SharedStringSstScan::empty()
        }
    }

    /// The region spans the whole record group, headers included, because those
    /// four-byte `Continue` headers are inside it and the open read them too.
    #[test]
    fn the_sst_region_spans_every_segment_and_the_headers_between_them() {
        // Two `Continue` payloads of 100 bytes at stream offsets 1,000 and
        // 1,104: one four-byte header sits between them.
        let scan = sst_scan(&[(1_000, 0, 100), (1_104, 100, 100)]);
        assert_eq!(
            sst_region(&scan, 4_096, SHARED_STRING_MAX_WINDOW_BYTES),
            Some((1_000, 204))
        );
    }

    #[test]
    fn the_sst_region_is_refused_when_it_does_not_fit_one_window() {
        let ceiling = SHARED_STRING_MAX_WINDOW_BYTES;
        let fits = sst_scan(&[(0, 0, ceiling as usize)]);
        assert_eq!(
            sst_region(&fits, u64::MAX, ceiling),
            Some((0, ceiling as usize))
        );
        let over = sst_scan(&[(0, 0, ceiling as usize + 1)]);
        assert_eq!(sst_region(&over, u64::MAX, ceiling), None);
    }

    #[test]
    fn the_sst_region_never_reaches_past_the_declared_stream() {
        // A segment table that claims more than the stream holds disables the
        // window; it is not clamped into a region that could leave a late entry
        // outside the retained bytes.
        let scan = sst_scan(&[(1_000, 0, 100)]);
        assert_eq!(
            sst_region(&scan, 1_100, SHARED_STRING_MAX_WINDOW_BYTES),
            Some((1_000, 100))
        );
        assert_eq!(
            sst_region(&scan, 1_099, SHARED_STRING_MAX_WINDOW_BYTES),
            None
        );
    }

    #[test]
    fn an_empty_or_unrepresentable_sst_region_disables_the_window() {
        assert_eq!(
            sst_region(
                &SharedStringSstScan::empty(),
                u64::MAX,
                SHARED_STRING_MAX_WINDOW_BYTES
            ),
            None
        );
        let overflowing = sst_scan(&[(u64::MAX, 0, 8)]);
        assert_eq!(
            sst_region(&overflowing, u64::MAX, SHARED_STRING_MAX_WINDOW_BYTES),
            None
        );
    }

    /// The binary search finds exactly what the linear walk it replaces found,
    /// on tables that include empty `Continue` payloads.
    #[test]
    fn the_segment_search_agrees_with_a_linear_walk() {
        let tables: [&[(u64, usize, usize)]; 6] = [
            &[],
            &[(0, 0, 10)],
            &[(0, 0, 10), (14, 10, 10), (28, 20, 10)],
            &[(0, 0, 0), (4, 0, 10), (18, 10, 0), (22, 10, 5)],
            &[(0, 0, 5), (9, 5, 0), (13, 5, 0), (17, 5, 7)],
            // A zero-length `Continue` payload at the very end of the table.
            &[(0, 0, 6), (10, 6, 4), (18, 10, 0)],
        ];
        for table in tables {
            let scan = sst_scan(table);
            let segments = scan.segments.as_slice();
            let total: usize = segments.iter().map(|segment| segment.len).sum();
            for logical in 0..total + 2 {
                let linear = segments.iter().position(|segment| {
                    logical >= segment.logical_offset
                        && logical < segment.logical_offset + segment.len
                });
                let found = locate_sst_segment(segments, logical).ok();
                assert_eq!(found, linear, "{table:?} at {logical}");
            }
        }
    }

    #[test]
    fn a_locator_outside_every_segment_is_refused_by_name() {
        // Both arms: a locator past a table that has segments, and any locator
        // at all against a table that has none.
        let scan = sst_scan(&[(0, 0, 10)]);
        for (segments, logical) in [(scan.segments.as_slice(), 10), (&[][..], 0)] {
            let error = locate_sst_segment(segments, logical)
                .expect_err("a locator outside every segment is refused");
            assert!(
                format!("{error}").contains("SST entry locator is outside its segments"),
                "{error}"
            );
        }
    }
}
