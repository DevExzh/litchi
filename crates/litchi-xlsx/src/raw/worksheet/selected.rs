//! Internal sparse `SpreadsheetML` worksheet-range streaming selection.
//!
//! This is a source-reader foundation, not a public `SourceWorksheet` route.
//! The scanner consumes the committed MCE stream together with the x14ac raw
//! observer in one pass and publishes an eligible result only after XML EOF.
//! A [`ScanOutcome::NotEligible`] result is never worksheet semantic validity:
//! callers must discard it and fall back to the existing materialized
//! worksheet parser, which performs the complete mandatory validation.
//!
//! # The ineligibility gate
//!
//! Once the scanner records an ineligibility reason the verdict is settled:
//! nothing the rest of the worksheet contains can make the scan eligible
//! again, and the caller is already required to discard the outcome and read
//! the worksheet through the materialized parser. The scanner therefore stops
//! the stream at that event with [`ActiveFlow::Stop`] instead of running it to
//! EOF. Every byte up to and including the marking event is parsed and
//! validated exactly as before, so every typed refusal located there keeps its
//! identity and still outranks the verdict; the bytes after it are read and
//! validated once, by the materialized parser that owns this worksheet's
//! mandatory validation and its first typed error. The verified OPC
//! reader still drains and CRC/size-verifies the whole part, because that
//! fence belongs to the reader and not to this scan.
//!
//! # Inert worksheet children
//!
//! A read scan (a coordinate or a rectangle, not an edit verifier's target
//! list) also admits the worksheet children the materialized parser does not
//! interpret for cells: a `sheetViews` or `pageMargins` subtree, whose only
//! checked content is the merge markup that parser refuses everywhere, a
//! `sheetFormatPr` whose attributes it would read without a repair or a
//! refusal, and the `spans` hint on a row. Anything else about these children
//! still settles an ineligible verdict, so the materialized parser keeps its
//! repairs and refusals. Target scans keep the original slice: a commit's
//! readback never depends on this stream validating markup the complete
//! verifier only skips.
//!
//! The implementation retains only physical records inside the requested
//! rectangle, one active-cell lexical scratch area, and bounded parser state.
//! It makes no fixed-memory, RSS, or OOM-safety claim. quick-xml, the MCE
//! stream, and observer callback allocations are outside this scanner's
//! bounded-state description; event and input limits provide the aggregate
//! bound for the stream.

use litchi_core::xml::is_xml_char;
use std::borrow::Cow;
use std::io::{BufRead, Cursor};

use litchi_ooxml_common::mce::{
    ActiveFlow, Capabilities, LimitKind as MceLimitKind, SemanticElement, SemanticEvent,
    StreamError, StreamLimits,
};
use litchi_sheet::{Cell as Address, Rect};
use quick_xml::encoding::Decoder;
use quick_xml::events::{BytesRef, BytesStart, Event};
use quick_xml::name::{Namespace, ResolveResult};
use quick_xml::reader::NsReader;

use super::super::formula::Range as FormulaRange;
use super::super::namespace::{SPREADSHEETML_NAMESPACE, STRICT_SPREADSHEETML_NAMESPACE};
use super::super::strings::{decode_spreadsheet_text, xml_text};
use super::model::{
    MAX_CELL_CHARACTERS, MAX_CELL_STYLE, MAX_ENCODED_CELL_BYTES, MAX_FORMULA_CHARACTERS,
    SheetDataStage, merge_successor,
};
use super::{parse_a1, parse_one_based_row, x14ac};
use crate::cell::{Cell, ErrorValue, Number, Text, Value};
use crate::error::{Result, allocation, invalid};
use crate::formula::{Cache, Formula, Kind};

const MAX_XML_DEPTH: usize = 256;
const MAX_GENERAL_REFERENCE_TOKEN_BYTES: usize = 12;
const MAX_MERGED_RANGES: usize = 16_384;
// The 12-byte cap keeps 8192 * 12 formula bytes and 32767 * 12 value bytes
// below MAX_ENCODED_CELL_BYTES (458738); inline numeric refs stay ineligible
// because `_xHHHH_` decoding could otherwise compose around the encoded bound.
const X14AC_NAMESPACE: &[u8] = x14ac::NAMESPACE;

/// One-coordinate compatibility result from the worksheet range scanner.
///
/// `cell: None` means that the requested coordinate has no stored `<c>` record
/// or that a valid non-formula shared-string record was deferred. The latter
/// is identified by [`SelectedCell::dependencies`] retaining its shared-string
/// index. `Some(Cell::Empty)` is an explicitly stored empty cell. The range
/// API exposes the same distinction through [`SelectedRecord::payload`].
#[derive(Debug)]
pub struct SelectedCell {
    /// Requested coordinate, retained so later source readers can bind the
    /// result without reconstructing the selector.
    pub address: Address,
    /// Stored semantic cell. `None` means either that the coordinate has no
    /// `<c>` record or that a valid non-formula shared-string record was
    /// deferred; the dependency metadata identifies the latter. An explicit
    /// empty record is represented by `Cell::Empty`.
    pub cell: Option<Cell>,
    /// Merged range covering the requested coordinate when it is not the
    /// merge anchor. The range is absent for anchors and unmerged cells.
    pub covering_merge: Option<Rect>,
    /// Bounded dependency metadata observed while scanning the complete
    /// worksheet stream.
    pub dependencies: SelectedDependencies,
}

/// One physical cell record retained by a rectangular worksheet selection.
///
/// The range scanner is sparse: absent coordinates do not produce records.
/// An explicit empty `<c>` record is represented by
/// [`SelectedPayload::Cell`] containing [`Cell::Empty`]. A valid non-formula
/// shared-string record is deferred as [`SelectedPayload::SharedString`].
#[derive(Debug)]
pub struct SelectedRecord {
    /// Physical worksheet coordinate of the stored `<c>` record.
    pub address: Address,
    /// Exactly one retained payload. The tagged representation keeps the
    /// scanner's invariant in the type and avoids carrying two independent
    /// option discriminants for every physical record.
    pub payload: SelectedPayload,
}

/// The mutually exclusive payload retained for one selected physical cell.
///
/// A selected record is either a fully validated semantic cell or a deferred
/// shared-string reference. The scanner never publishes a record without one
/// of these payloads, so callers do not need to reproduce the former
/// both/neither defensive check before resolving it.
#[derive(Debug)]
#[non_exhaustive]
pub enum SelectedPayload {
    /// A fully validated semantic cell, including an explicit empty cell.
    Cell(Cell),
    /// A zero-based shared-string index whose text is resolved after the
    /// worksheet reader has been released.
    SharedString(u32),
}

/// Sparse physical records retained by an eligible rectangular scan.
#[derive(Debug)]
pub struct SelectedCells {
    /// Stored `<c>` records inside the requested rectangle, in source order.
    /// Missing coordinates are intentionally omitted.
    pub cells: Vec<SelectedRecord>,
    /// Dependency metadata observed across the complete worksheet stream.
    pub dependencies: SelectedDependencies,
}

/// Dependency metadata retained by an eligible selected worksheet scan.
///
/// All indexes are zero-based and are retained without resolving workbook
/// parts. `None` means that no matching reference was observed. The maxima
/// include unselected cells, so callers can use them to bound the dependency
/// tables needed by a later materialized read.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub struct SelectedDependencies {
    /// Largest shared-string index referenced by any non-formula `t="s"`
    /// cell with a valid `<v>` value.
    pub max_shared_string_index: Option<u32>,
    /// Largest direct cell style index present in any valid `c@s` attribute.
    /// Row and column style inheritance is not represented; it makes the scan
    /// [`NotEligibleReason::Styles`] instead.
    pub max_direct_style_index: Option<u32>,
    /// Shared-string index referenced by the requested cell, when that cell is
    /// a valid non-formula `t="s"` cell. `Some` identifies a deferred selected
    /// cell and is distinct from a missing coordinate or an explicit empty
    /// cell. For a range scan this compatibility field is populated only when
    /// exactly one physical record was selected; use
    /// [`SelectedRecord::payload`] for per-record indexes.
    pub target_shared_string_index: Option<u32>,
}

/// Why a worksheet was structurally valid but outside the scanner's first
/// parity slice. The caller must use the eager materialized parser for these
/// cases.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum NotEligibleReason {
    /// The worksheet contains a structure outside the first streaming slice.
    UnsupportedStructure,
    /// Merge anchors and covered-cell semantics require worksheet-wide state.
    MergeSemantics,
    /// A shared-string reference has lexical content outside the bounded
    /// index form retained by the scanner.
    SharedStrings,
    /// Styles or inherited row/column formatting are not selected-cell safe.
    Styles,
    /// Shared, array, data-table, or otherwise deferred formula semantics.
    FormulaSemantics,
    /// Rich inline runs are not flattened by this scalar-only scanner.
    RichInlineText,
    /// The cell type is not part of the supported scalar value slice.
    UnsupportedCellType,
    /// The source order is not strictly ascending for eligible selection.
    Ordering,
    /// A text payload contains an XML reference unavailable to this observer.
    GeneralReference,
    /// A number or boolean value lexical is malformed. The materialized
    /// parser repairs and records it (see `crate::leniency`); this scanner never repairs.
    IrregularValue,
}

/// Result of one bounded selected-cell stream.
#[derive(Debug)]
pub enum ScanOutcome {
    /// The selected coordinate was scanned with the first-slice semantics.
    Eligible(SelectedCell),
    /// Full worksheet semantics were deferred; the caller must use the
    /// materialized parser, which owns the mandatory validation and the first
    /// typed error for this worksheet. The scan stops at the event that
    /// settled the verdict and does not read the rest of the worksheet.
    NotEligible(NotEligibleReason),
}

/// Result of one bounded rectangular worksheet stream.
#[derive(Debug)]
pub enum RangeScanOutcome {
    /// The selected physical records were scanned with the first-slice
    /// semantics.
    Eligible(SelectedCells),
    /// Full worksheet semantics were deferred; the caller must use the
    /// materialized parser, which owns the mandatory validation and the first
    /// typed error for this worksheet. The scan stops at the event that
    /// settled the verdict and does not read the rest of the worksheet.
    NotEligible(NotEligibleReason),
}

/// Result returned by the selected worksheet stream.
///
/// MCE, XML, raw x14ac, input, and allocation failures remain separate typed
/// stream errors; `NotEligible` is carried inside the successful result.
pub type StreamResult<T> = std::result::Result<T, StreamError<crate::Error, crate::Error>>;

/// Scan one requested coordinate through a source worksheet stream.
///
/// The returned eligible value is published only after the shared MCE/XML
/// stream reaches EOF. A successful [`RangeScanOutcome::NotEligible`] outcome
/// is not a semantic success, and callers are required to fall back to the
/// existing materialized parser, which owns the mandatory validation. Input,
/// XML/MCE, raw x14ac, and allocation failures observed by the stream remain
/// typed stream errors and are never converted to `NotEligible`, and an
/// ineligible outcome is published only after every such failure located up to
/// and including the marking event has had its chance to outrank it.
#[expect(
    clippy::result_large_err,
    reason = "The stream error intentionally retains typed primary plus raw/active callback diagnostics; boxing it would change the established API."
)]
pub fn scan_range(
    input: &mut dyn BufRead,
    capabilities: &Capabilities,
    limits: &StreamLimits,
    requested: Rect,
) -> StreamResult<RangeScanOutcome> {
    scan_stream(input, capabilities, limits, requested).map(|(outcome, _)| outcome)
}

#[expect(
    clippy::result_large_err,
    reason = "The stream error intentionally retains typed primary plus raw/active callback diagnostics; boxing it would change the established API."
)]
fn scan_stream(
    input: &mut dyn BufRead,
    capabilities: &Capabilities,
    limits: &StreamLimits,
    requested: Rect,
) -> StreamResult<(RangeScanOutcome, Option<Rect>)> {
    // Only the materialized worksheet reader decodes UTF-16. Peek at the
    // existing buffer so normal selections continue on the same stream.
    if limits.validate().is_ok() {
        let mut saved = [0; 4];
        let prefix = super::encoding::stream_prefix(input, &mut saved).map_err(|error| {
            StreamError::Input {
                error,
                prior_mce_error: None,
                raw_error: None,
                active_error: None,
            }
        })?;
        let Some(prefix) = prefix else {
            return Ok((
                RangeScanOutcome::NotEligible(NotEligibleReason::UnsupportedStructure),
                None,
            ));
        };
        if !prefix.is_empty() {
            let mut replay = std::io::Read::chain(prefix, input);
            return scan_stream_with_targets(&mut replay, capabilities, limits, requested, None);
        }
    }
    scan_stream_with_targets(input, capabilities, limits, requested, None)
}

/// Scan one worksheet while retaining only the sorted target coordinates.
///
/// The ordinary range scanner intentionally retains every physical record in
/// its rectangle. Edit verification often has a sparse set of changed cells
/// spread over a whole sheet; retaining the bounding rectangle would turn a
/// small verification into a second materialized worksheet. This internal
/// variant keeps the same complete stream validation while using binary search
/// over the caller-owned, sorted target list for retention.
#[expect(
    clippy::result_large_err,
    reason = "The stream error intentionally retains typed primary plus raw/active callback diagnostics; boxing it would change the established API."
)]
pub(crate) fn scan_targets(
    input: &mut dyn BufRead,
    capabilities: &Capabilities,
    limits: &StreamLimits,
    targets: &[Address],
) -> StreamResult<RangeScanOutcome> {
    let requested = Rect::ALL;
    scan_stream_with_targets(input, capabilities, limits, requested, Some(targets))
        .map(|(outcome, _)| outcome)
}

#[expect(
    clippy::result_large_err,
    reason = "The stream error intentionally retains typed primary plus raw/active callback diagnostics; boxing it would change the established API."
)]
fn scan_stream_with_targets(
    input: &mut dyn BufRead,
    capabilities: &Capabilities,
    limits: &StreamLimits,
    requested: Rect,
    targets: Option<&[Address]>,
) -> StreamResult<(RangeScanOutcome, Option<Rect>)> {
    let mut scanner = Scanner::new(requested, targets);
    // `Scanner::event` answers `ActiveFlow::Stop` for the event that settles
    // an ineligible verdict, so the stream ends there instead of running to
    // EOF. `Scanner::finish` reports that verdict unchanged. An eligible scan
    // still runs to EOF, so a target scan keeps validating the complete
    // stream.
    let result = x14ac::capture_stream_with_stoppable_active(
        input,
        capabilities,
        limits,
        x14ac::RowMode::ValidateOnly,
        |event| scanner.event(event),
    );
    match result {
        Ok(_) => scanner.finish().map_err(|error| StreamError::Callback {
            raw_error: None,
            active_error: Some(error),
        }),
        Err(error) => Err(error),
    }
}

/// Scan sorted target cells from an in-memory worksheet without constructing
/// the MCE semantic element/attribute snapshots used by the general scanner.
///
/// The plain path is deliberately narrow: it accepts only the core scalar
/// worksheet shape with no styles, formulas, shared strings, inline strings,
/// merges, extensions, or compatibility markup. Any other valid shape falls
/// back to the existing MCE scanner, while malformed XML and resource errors
/// remain typed failures. The in-memory caller uses this path after its own
/// bounded worksheet rewrite, so the XML input is borrowed throughout the
/// ordinary dense numeric case.
#[expect(
    clippy::result_large_err,
    reason = "The stream error intentionally retains typed primary plus raw/active callback diagnostics; boxing it would change the established API."
)]
pub(crate) fn scan_targets_bytes(
    content: &[u8],
    capabilities: &Capabilities,
    limits: &StreamLimits,
    targets: &[Address],
) -> StreamResult<RangeScanOutcome> {
    if let Err(error) = limits.validate() {
        return Err(StreamError::Mce {
            error,
            prior_mce_error: None,
            raw_error: None,
            active_error: None,
        });
    }
    if !plain_limits_match_default(limits) {
        let mut input = Cursor::new(content);
        return scan_targets(&mut input, capabilities, limits, targets);
    }
    match scan_plain_targets(content, limits, targets) {
        Ok(PlainScan::Eligible(selected)) => Ok(RangeScanOutcome::Eligible(selected)),
        Err(PlainScanError::Fallback) => {
            let mut input = Cursor::new(content);
            scan_targets(&mut input, capabilities, limits, targets)
        },
        // The authoritative scanner drains the source after an active
        // callback failure. Re-run it for direct-path semantic failures so a
        // later XML/MCE error retains the same primary-error precedence.
        Err(PlainScanError::Callback(_error)) => {
            let mut input = Cursor::new(content);
            scan_targets(&mut input, capabilities, limits, targets)
        },
        Err(PlainScanError::Limit {
            kind,
            observed,
            maximum,
        }) => Err(StreamError::Mce {
            error: litchi_ooxml_common::mce::Error::LimitExceeded {
                kind,
                observed,
                maximum,
            },
            prior_mce_error: None,
            raw_error: None,
            active_error: None,
        }),
    }
}

#[cfg(test)]
pub(crate) fn scan_targets_bytes_uses_plain_path(
    content: &[u8],
    limits: &StreamLimits,
    targets: &[Address],
) -> bool {
    plain_limits_match_default(limits)
        && matches!(
            scan_plain_targets(content, limits, targets),
            Ok(PlainScan::Eligible(_))
        )
}

/// The direct scanner has no MCE branch state. Keep its hot path identical to
/// the ordinary default profile while routing every caller-customized event,
/// namespace, directive, depth, or name budget through the established
/// bounded MCE scanner. The sparse verifier lowers only the source and output
/// byte bounds to the already materialized input size; those remain enforced
/// directly by the input check below.
fn plain_limits_match_default(limits: &StreamLimits) -> bool {
    let defaults = StreamLimits::default();
    limits.max_events == defaults.max_events
        && limits.max_event_bytes == defaults.max_event_bytes
        && limits.max_attributes_per_event == defaults.max_attributes_per_event
        && limits.max_attribute_bytes_per_event == defaults.max_attribute_bytes_per_event
        && limits.max_context_bytes == defaults.max_context_bytes
        && limits.max_name_bytes == defaults.max_name_bytes
        && limits.processing.max_depth == defaults.processing.max_depth
        && limits.processing.max_namespace_bindings == defaults.processing.max_namespace_bindings
        && limits.processing.max_directive_tokens == defaults.processing.max_directive_tokens
        && limits.processing.max_choices_per_alternate
            == defaults.processing.max_choices_per_alternate
}

#[derive(Debug)]
enum PlainScan {
    Eligible(SelectedCells),
}

#[derive(Debug)]
enum PlainScanError {
    Callback(crate::Error),
    Fallback,
    Limit {
        kind: MceLimitKind,
        observed: usize,
        maximum: usize,
    },
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum PlainFrame {
    Worksheet,
    Dimension,
    SheetData,
    Row,
    Cell,
    Value,
}

#[derive(Debug)]
struct PlainCell {
    address: Address,
    selected: bool,
    saw_value: bool,
    value: String,
    value_bytes: usize,
    value_characters: usize,
}

#[derive(Debug)]
struct PlainScanner<'a> {
    targets: &'a [Address],
    stack: Vec<PlainFrame>,
    row: Option<(u32, u32)>,
    previous_row: u32,
    root_seen: bool,
    root_closed: bool,
    declaration_seen: bool,
    pre_root_event_seen: bool,
    seen_dimension: bool,
    seen_sheet_data: bool,
    selected: Vec<SelectedRecord>,
    cell: Option<PlainCell>,
    numeric_value_scratch: String,
}

impl<'a> PlainScanner<'a> {
    fn new(targets: &'a [Address]) -> Result<Self> {
        let mut selected = Vec::new();
        selected
            .try_reserve(targets.len())
            .map_err(|source| allocation("plain selected worksheet records", source))?;
        Ok(Self {
            targets,
            stack: Vec::new(),
            row: None,
            previous_row: 0,
            root_seen: false,
            root_closed: false,
            declaration_seen: false,
            pre_root_event_seen: false,
            seen_dimension: false,
            seen_sheet_data: false,
            selected,
            cell: None,
            numeric_value_scratch: String::new(),
        })
    }

    fn push(&mut self, frame: PlainFrame) -> std::result::Result<(), PlainScanError> {
        if self.stack.len() >= MAX_XML_DEPTH {
            return Err(PlainScanError::Limit {
                kind: MceLimitKind::Depth,
                observed: self.stack.len().checked_add(1).unwrap_or(usize::MAX),
                maximum: MAX_XML_DEPTH,
            });
        }
        self.stack.try_reserve(1).map_err(|source| {
            PlainScanError::Callback(allocation("plain worksheet stack", source))
        })?;
        self.stack.push(frame);
        Ok(())
    }

    fn start(
        &mut self,
        namespace: &ResolveResult<'_>,
        element: &BytesStart<'_>,
        decoder: Decoder,
        limits: &StreamLimits,
        empty: bool,
    ) -> std::result::Result<(), PlainScanError> {
        if element.name().as_ref().len() > limits.max_name_bytes {
            return Err(PlainScanError::Fallback);
        }
        if !plain_spreadsheetml(namespace) {
            return if self.stack.is_empty() {
                Err(PlainScanError::Callback(invalid(
                    "plain worksheet scanner encountered a non-SpreadsheetML root",
                )))
            } else {
                Err(PlainScanError::Fallback)
            };
        }
        let local = element.name().local_name();
        let local = local.as_ref();
        let parent = self.stack.last().copied();
        match (parent, local) {
            (None, b"worksheet") => {
                if self.root_seen || self.root_closed {
                    return Err(PlainScanError::Callback(invalid(
                        "worksheet XML has multiple worksheet roots",
                    )));
                }
                plain_attributes(element, decoder, PlainAttributeSet::Root, limits)?;
                self.root_seen = true;
                if empty {
                    self.root_closed = true;
                } else {
                    self.push(PlainFrame::Worksheet)?;
                }
            },
            (Some(PlainFrame::Worksheet), b"dimension") => {
                if self.seen_sheet_data {
                    return Err(PlainScanError::Callback(invalid(
                        "worksheet dimension appears after column or cell data",
                    )));
                }
                if self.seen_dimension {
                    return Err(PlainScanError::Callback(invalid(
                        "worksheet has duplicate dimension elements",
                    )));
                }
                self.seen_dimension = true;
                let attrs =
                    plain_attributes(element, decoder, PlainAttributeSet::Dimension, limits)?;
                let Some(reference) = attrs.reference else {
                    return Err(PlainScanError::Callback(invalid(
                        "worksheet dimension is missing ref",
                    )));
                };
                Rect::from_a1(reference).map_err(|error| {
                    PlainScanError::Callback(invalid(format!(
                        "invalid worksheet dimension '{reference}': {error}"
                    )))
                })?;
                if !empty {
                    self.push(PlainFrame::Dimension)?;
                }
            },
            (Some(PlainFrame::Worksheet), b"sheetData") => {
                plain_attributes(element, decoder, PlainAttributeSet::Empty, limits)?;
                if self.seen_sheet_data {
                    return Err(PlainScanError::Callback(invalid(
                        "worksheet has duplicate sheetData",
                    )));
                }
                self.seen_sheet_data = true;
                if empty {
                    return Err(PlainScanError::Fallback);
                }
                self.push(PlainFrame::SheetData)?;
            },
            (Some(PlainFrame::SheetData), b"row") => {
                let attrs = plain_attributes(element, decoder, PlainAttributeSet::Row, limits)?;
                let number = match attrs.reference {
                    Some(value) => parse_one_based_row(value).map_err(PlainScanError::Callback)?,
                    None => self
                        .previous_row
                        .checked_add(1)
                        .filter(|value| *value <= litchi_sheet::ROWS)
                        .ok_or_else(|| {
                            PlainScanError::Callback(invalid(
                                "inferred worksheet row exceeds the spreadsheet grid",
                            ))
                        })?,
                };
                if self.previous_row != 0 {
                    if number < self.previous_row {
                        return Err(PlainScanError::Fallback);
                    }
                    if number == self.previous_row {
                        return Err(PlainScanError::Callback(invalid(format!(
                            "duplicate worksheet row {number}"
                        ))));
                    }
                }
                self.previous_row = number;
                self.row = Some((number, 0));
                if empty {
                    return Err(PlainScanError::Fallback);
                }
                self.push(PlainFrame::Row)?;
            },
            (Some(PlainFrame::Row), b"c") => {
                let attrs = plain_attributes(element, decoder, PlainAttributeSet::Cell, limits)?;
                let (row, last_column) = self.row.ok_or_else(|| {
                    PlainScanError::Callback(invalid("worksheet cell outside a row"))
                })?;
                let column = match attrs.reference {
                    Some(reference) => {
                        let (reference_row, column) = parse_a1(reference).map_err(|error| {
                            PlainScanError::Callback(invalid(format!(
                                "invalid worksheet cell reference '{reference}': {error}"
                            )))
                        })?;
                        if reference_row != row {
                            return Err(PlainScanError::Callback(invalid(format!(
                                "cell reference '{reference}' does not belong to row {row}"
                            ))));
                        }
                        column
                    },
                    None => last_column
                        .checked_add(1)
                        .filter(|value| *value <= litchi_sheet::COLUMNS)
                        .ok_or_else(|| {
                            PlainScanError::Callback(invalid(
                                "inferred worksheet column exceeds the spreadsheet grid",
                            ))
                        })?,
                };
                if last_column != 0 {
                    if column < last_column {
                        return Err(PlainScanError::Fallback);
                    }
                    if column == last_column {
                        return Err(PlainScanError::Callback(invalid(format!(
                            "duplicate worksheet cell at row {row}, column {column}"
                        ))));
                    }
                }
                self.row = Some((row, column));
                let address = Address::at(row - 1, column - 1).map_err(|_error| {
                    PlainScanError::Callback(invalid("worksheet cell address exceeds the grid"))
                })?;
                let selected = self.targets.binary_search(&address).is_ok();
                self.cell = Some(PlainCell {
                    address,
                    selected,
                    saw_value: false,
                    value: std::mem::take(&mut self.numeric_value_scratch),
                    value_bytes: 0,
                    value_characters: 0,
                });
                if let Some(cell) = self.cell.as_mut() {
                    cell.value.clear();
                }
                if empty {
                    self.finish_cell()?;
                } else {
                    self.push(PlainFrame::Cell)?;
                }
            },
            (Some(PlainFrame::Cell), b"v") => {
                plain_attributes(element, decoder, PlainAttributeSet::Empty, limits)?;
                let cell = self.cell.as_mut().ok_or_else(|| {
                    PlainScanError::Callback(invalid("worksheet value outside a cell"))
                })?;
                if cell.saw_value {
                    return Err(PlainScanError::Callback(invalid(
                        "duplicate worksheet cell value",
                    )));
                }
                cell.saw_value = true;
                if !empty {
                    self.push(PlainFrame::Value)?;
                }
            },
            _ => return Err(PlainScanError::Fallback),
        }
        Ok(())
    }

    fn finish_cell(&mut self) -> std::result::Result<(), PlainScanError> {
        let cell = self
            .cell
            .take()
            .ok_or_else(|| PlainScanError::Callback(invalid("missing worksheet cell")))?;
        let PlainCell {
            address,
            selected,
            saw_value,
            value,
            ..
        } = cell;
        if selected {
            let semantic = if saw_value && !value.trim().is_empty() {
                // A malformed lexical is repaired by the materialized parser,
                // never by this scanner.
                let number =
                    Number::new(value.into_boxed_str()).map_err(|_| PlainScanError::Fallback)?;
                Cell::Value(Value::Number(number))
            } else {
                Cell::Empty
            };
            self.selected.push(SelectedRecord {
                address,
                payload: SelectedPayload::Cell(semantic),
            });
        } else {
            if saw_value && !value.trim().is_empty() {
                Number::validate_lexical(&value).map_err(|_| PlainScanError::Fallback)?;
            }
            self.numeric_value_scratch = value;
        }
        Ok(())
    }

    fn end(
        &mut self,
        element: &quick_xml::events::BytesEnd<'_>,
    ) -> std::result::Result<(), PlainScanError> {
        let Some(frame) = self.stack.pop() else {
            return Err(PlainScanError::Callback(invalid(
                "worksheet XML has an unexpected end",
            )));
        };
        let expected = match frame {
            PlainFrame::Worksheet => b"worksheet".as_slice(),
            PlainFrame::Dimension => b"dimension".as_slice(),
            PlainFrame::SheetData => b"sheetData".as_slice(),
            PlainFrame::Row => b"row".as_slice(),
            PlainFrame::Cell => b"c".as_slice(),
            PlainFrame::Value => b"v".as_slice(),
        };
        if element.name().local_name().as_ref() != expected {
            return Err(PlainScanError::Callback(invalid(
                "worksheet XML has an unexpected semantic end",
            )));
        }
        match frame {
            PlainFrame::Worksheet => self.root_closed = true,
            PlainFrame::Dimension | PlainFrame::SheetData | PlainFrame::Value => {},
            PlainFrame::Row => self.row = None,
            PlainFrame::Cell => self.finish_cell()?,
        }
        Ok(())
    }

    fn text(
        &mut self,
        value: &quick_xml::events::BytesText<'_>,
    ) -> std::result::Result<(), PlainScanError> {
        let Some(frame) = self.stack.last().copied() else {
            if value.as_ref().iter().all(u8::is_ascii_whitespace) {
                return Ok(());
            }
            return Err(PlainScanError::Fallback);
        };
        if frame != PlainFrame::Value {
            if value.as_ref().iter().all(u8::is_ascii_whitespace) {
                return Ok(());
            }
            return Err(PlainScanError::Fallback);
        }
        let decoded = value
            .xml10_content()
            .map_err(|_| PlainScanError::Fallback)?;
        self.append_value(decoded.as_ref())
    }

    fn append_value(&mut self, text: &str) -> std::result::Result<(), PlainScanError> {
        let cell = self.cell.as_mut().ok_or_else(|| {
            PlainScanError::Callback(invalid("worksheet value text outside a cell"))
        })?;
        cell.value_bytes = cell
            .value_bytes
            .checked_add(text.len())
            .filter(|length| *length <= MAX_ENCODED_CELL_BYTES)
            .ok_or_else(|| {
                PlainScanError::Callback(invalid("selected worksheet cell value is too large"))
            })?;
        cell.value_characters = cell
            .value_characters
            .checked_add(text.chars().count())
            .filter(|length| *length <= MAX_CELL_CHARACTERS)
            .ok_or_else(|| {
                PlainScanError::Callback(invalid(format!(
                    "selected worksheet cell value exceeds {MAX_CELL_CHARACTERS} characters"
                )))
            })?;
        cell.value.try_reserve(text.len()).map_err(|source| {
            PlainScanError::Callback(allocation("selected worksheet cell value", source))
        })?;
        cell.value.push_str(text);
        Ok(())
    }

    fn finish(self) -> std::result::Result<SelectedCells, PlainScanError> {
        if !self.root_seen || !self.root_closed || !self.stack.is_empty() {
            return Err(PlainScanError::Callback(invalid(
                "worksheet XML has an incomplete SpreadsheetML worksheet root",
            )));
        }
        if !self.seen_sheet_data {
            return Err(PlainScanError::Callback(invalid(
                "worksheet XML is missing required sheetData",
            )));
        }
        Ok(SelectedCells {
            cells: self.selected,
            dependencies: SelectedDependencies::default(),
        })
    }
}

#[derive(Clone, Copy)]
enum PlainAttributeSet {
    Root,
    Dimension,
    Row,
    Cell,
    Empty,
}

struct PlainAttributes<'a> {
    reference: Option<&'a str>,
}

// quick-xml's duplicate check is on only for tags that may declare namespaces,
// and every path through the loop below returns at or before the second
// attribute, so the check compares at most one pair of names.
#[allow(clippy::disallowed_methods)]
fn plain_attributes<'a>(
    element: &'a BytesStart<'_>,
    _decoder: Decoder,
    set: PlainAttributeSet,
    limits: &StreamLimits,
) -> std::result::Result<PlainAttributes<'a>, PlainScanError> {
    let mut reference = None;
    let mut seen_reference = false;
    let mut count = 0usize;
    let mut bytes = 0usize;
    let check_duplicates = element
        .attributes_raw()
        .windows(b"xmlns".len())
        .any(|window| window == b"xmlns");
    let mut attributes = element.attributes();
    attributes.with_checks(check_duplicates);
    for attribute in attributes {
        let attribute = attribute.map_err(|_error| PlainScanError::Fallback)?;
        count = count.checked_add(1).ok_or(PlainScanError::Limit {
            kind: MceLimitKind::Attributes,
            observed: usize::MAX,
            maximum: limits.max_attributes_per_event,
        })?;
        bytes = bytes
            .checked_add(attribute.key.as_ref().len())
            .and_then(|bytes| bytes.checked_add(attribute.value.as_ref().len()))
            .ok_or(PlainScanError::Limit {
                kind: MceLimitKind::AttributeBytes,
                observed: usize::MAX,
                maximum: limits.max_attribute_bytes_per_event,
            })?;
        if count > limits.max_attributes_per_event {
            return Err(PlainScanError::Limit {
                kind: MceLimitKind::Attributes,
                observed: count,
                maximum: limits.max_attributes_per_event,
            });
        }
        if bytes > limits.max_attribute_bytes_per_event {
            return Err(PlainScanError::Limit {
                kind: MceLimitKind::AttributeBytes,
                observed: bytes,
                maximum: limits.max_attribute_bytes_per_event,
            });
        }
        let key = attribute.key.as_ref();
        if key == b"xmlns" {
            if !matches!(set, PlainAttributeSet::Root) {
                return Err(PlainScanError::Fallback);
            }
            continue;
        }
        if key.starts_with(b"xmlns:") {
            return Err(PlainScanError::Fallback);
        }
        if key.len() > limits.max_name_bytes {
            return Err(PlainScanError::Fallback);
        }
        let allowed = match set {
            PlainAttributeSet::Root | PlainAttributeSet::Empty => None,
            PlainAttributeSet::Dimension => Some(b"ref".as_slice()),
            PlainAttributeSet::Row | PlainAttributeSet::Cell => Some(b"r".as_slice()),
        };
        if allowed != Some(key) {
            return Err(PlainScanError::Fallback);
        }
        if seen_reference {
            return Err(PlainScanError::Fallback);
        }
        seen_reference = true;
        let value = match attribute.value {
            Cow::Borrowed(value) => value,
            Cow::Owned(_) => return Err(PlainScanError::Fallback),
        };
        if value.contains(&b'&') {
            return Err(PlainScanError::Fallback);
        }
        reference = Some(std::str::from_utf8(value).map_err(|_| PlainScanError::Fallback)?);
    }
    Ok(PlainAttributes { reference })
}

fn plain_spreadsheetml(namespace: &ResolveResult<'_>) -> bool {
    matches!(
        namespace,
        ResolveResult::Bound(Namespace(value))
            if *value == SPREADSHEETML_NAMESPACE || *value == STRICT_SPREADSHEETML_NAMESPACE
    )
}

fn scan_plain_targets(
    content: &[u8],
    limits: &StreamLimits,
    targets: &[Address],
) -> std::result::Result<PlainScan, PlainScanError> {
    if content.len() > limits.processing.max_input_bytes {
        return Err(PlainScanError::Limit {
            kind: MceLimitKind::InputBytes,
            observed: content.len(),
            maximum: limits.processing.max_input_bytes,
        });
    }
    let mut reader = NsReader::from_reader(content);
    reader.config_mut().trim_text(false);
    reader.config_mut().check_end_names = true;
    reader.config_mut().check_comments = true;
    reader
        .resolver_mut()
        .set_max_declarations_per_element(limits.max_attributes_per_event);
    let mut scanner = PlainScanner::new(targets).map_err(PlainScanError::Callback)?;
    let mut events = 0usize;
    loop {
        let event = reader.read_event().map_err(|_| PlainScanError::Fallback)?;
        if !matches!(&event, Event::Eof | Event::DocType(_) | Event::PI(_)) {
            events = events.checked_add(1).ok_or(PlainScanError::Limit {
                kind: MceLimitKind::Events,
                observed: usize::MAX,
                maximum: limits.max_events,
            })?;
            if events > limits.max_events {
                return Err(PlainScanError::Limit {
                    kind: MceLimitKind::Events,
                    observed: events,
                    maximum: limits.max_events,
                });
            }
        }
        let (namespace, event) = reader.resolver().resolve_event(event);
        let event_bytes = match &event {
            Event::Start(value) => value.as_ref().len().saturating_add(2),
            Event::Empty(value) => value.as_ref().len().saturating_add(3),
            Event::End(value) => value.as_ref().len().saturating_add(3),
            Event::Text(value) => value.as_ref().len(),
            Event::CData(value) => value.as_ref().len().saturating_add(12),
            Event::Comment(value) => value.as_ref().len().saturating_add(7),
            Event::Decl(value) => value.as_ref().len().saturating_add(4),
            Event::GeneralRef(value) => value.as_ref().len().saturating_add(2),
            Event::DocType(value) => value.as_ref().len().saturating_add(10),
            Event::PI(value) => value.as_ref().len().saturating_add(4),
            Event::Eof => 0,
        };
        if event_bytes > limits.max_event_bytes {
            return Err(PlainScanError::Limit {
                kind: MceLimitKind::EventBytes,
                observed: event_bytes,
                maximum: limits.max_event_bytes,
            });
        }
        if !matches!(&event, Event::Eof | Event::Decl(_)) && !scanner.root_seen {
            scanner.pre_root_event_seen = true;
        }
        match event {
            Event::Start(element) => {
                scanner.start(&namespace, &element, reader.decoder(), limits, false)?
            },
            Event::Empty(element) => {
                scanner.start(&namespace, &element, reader.decoder(), limits, true)?
            },
            Event::End(element) => scanner.end(&element)?,
            Event::Text(value) => scanner.text(&value)?,
            Event::CData(_) | Event::GeneralRef(_) | Event::DocType(_) | Event::PI(_) => {
                return Err(PlainScanError::Fallback);
            },
            Event::Decl(_value) => {
                if scanner.root_seen || scanner.declaration_seen || scanner.pre_root_event_seen {
                    return Err(PlainScanError::Fallback);
                }
                scanner.declaration_seen = true;
            },
            Event::Comment(value) => {
                if value.decode().is_err() {
                    return Err(PlainScanError::Fallback);
                }
            },
            Event::Eof => break,
        }
    }
    scanner.finish().map(PlainScan::Eligible)
}

/// Scan one requested coordinate through a source worksheet stream.
///
/// This compatibility wrapper uses the rectangular scanner with a one-cell
/// rectangle. A successful eligible result contains `None` for a missing
/// coordinate, `Some(Cell::Empty)` for an explicit empty record, or the
/// deferred shared-string representation used by the original API. The
/// result is published only after the shared MCE/XML stream reaches EOF.
#[expect(
    clippy::result_large_err,
    reason = "The stream error intentionally retains typed primary plus raw/active callback diagnostics; boxing it would change the established API."
)]
pub fn scan(
    input: &mut dyn BufRead,
    capabilities: &Capabilities,
    limits: &StreamLimits,
    requested: Address,
) -> StreamResult<ScanOutcome> {
    let (outcome, covering_merge) =
        scan_stream(input, capabilities, limits, Rect::single(requested))?;
    match outcome {
        RangeScanOutcome::NotEligible(reason) => Ok(ScanOutcome::NotEligible(reason)),
        RangeScanOutcome::Eligible(selected) => {
            let mut records = selected.cells;
            let record = match records.len() {
                0 => None,
                1 => records.pop(),
                _ => {
                    return Err(StreamError::Callback {
                        raw_error: None,
                        active_error: Some(invalid(
                            "one-cell worksheet selection produced multiple records",
                        )),
                    });
                },
            };
            let mut dependencies = selected.dependencies;
            dependencies.target_shared_string_index =
                record.as_ref().and_then(|record| match &record.payload {
                    SelectedPayload::Cell(_) => None,
                    SelectedPayload::SharedString(index) => Some(*index),
                });
            Ok(ScanOutcome::Eligible(SelectedCell {
                address: requested,
                cell: record.and_then(|record| match record.payload {
                    SelectedPayload::Cell(cell) => Some(cell),
                    SelectedPayload::SharedString(_) => None,
                }),
                covering_merge,
                dependencies,
            }))
        },
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Frame {
    Worksheet,
    Dimension,
    SheetData,
    MergeCells,
    MergeCell,
    Row,
    Cell,
    Formula,
    Value,
    Inline,
    InlineText,
    /// `sheetFormatPr`, admitted by a read scan with checked attributes.
    SheetFormat,
    /// A `sheetViews` or `pageMargins` subtree, admitted by a read scan.
    /// The materialized parser models neither, so nothing inside changes a
    /// cell; only the merge markup it refuses everywhere is checked here.
    Inert,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum CellKind {
    Untyped,
    Numeric,
    Boolean,
    Error,
    String,
    InlineString,
    SharedString,
    Date,
    Unknown,
}

impl CellKind {
    fn from_attribute(value: Option<&str>) -> Self {
        match value {
            None => Self::Untyped,
            Some("n") => Self::Numeric,
            Some("b") => Self::Boolean,
            Some("e") => Self::Error,
            Some("str") => Self::String,
            Some("inlineStr") => Self::InlineString,
            Some("s") => Self::SharedString,
            Some("d") => Self::Date,
            Some(_) => Self::Unknown,
        }
    }

    fn uses_numeric_value_scratch(self) -> bool {
        matches!(self, Self::Untyped | Self::Numeric)
    }
}

#[derive(Debug)]
struct PendingCell {
    address: Address,
    kind: CellKind,
    saw_value: bool,
    value: String,
    value_bytes: usize,
    value_characters: usize,
    formula: Option<String>,
    formula_characters: usize,
    saw_inline: bool,
    inline: String,
    inline_bytes: usize,
    saw_inline_simple: bool,
}

impl PendingCell {
    fn new(address: Address, kind: CellKind, value: String) -> Self {
        Self {
            address,
            kind,
            saw_value: false,
            value,
            value_bytes: 0,
            value_characters: 0,
            formula: None,
            formula_characters: 0,
            saw_inline: false,
            inline: String::new(),
            inline_bytes: 0,
            saw_inline_simple: false,
        }
    }

    fn append_value(&mut self, text: &str) -> Result<()> {
        append_bounded(
            &mut self.value,
            &mut self.value_bytes,
            &mut self.value_characters,
            text,
            MAX_ENCODED_CELL_BYTES,
            MAX_CELL_CHARACTERS,
            "selected worksheet cell value",
        )
    }

    fn append_inline(&mut self, text: &str) -> Result<()> {
        self.inline_bytes = self
            .inline_bytes
            .checked_add(text.len())
            .filter(|length| *length <= MAX_ENCODED_CELL_BYTES)
            .ok_or_else(|| invalid("selected worksheet inline text is too large"))?;
        self.inline
            .try_reserve(text.len())
            .map_err(|source| allocation("selected worksheet inline text", source))?;
        self.inline.push_str(text);
        Ok(())
    }

    fn append_formula(&mut self, text: &str) -> Result<()> {
        let characters = text.chars().count();
        self.formula_characters = self
            .formula_characters
            .checked_add(characters)
            .filter(|length| *length <= MAX_FORMULA_CHARACTERS)
            .ok_or_else(|| {
                invalid(format!(
                    "selected worksheet formula exceeds {MAX_FORMULA_CHARACTERS} characters"
                ))
            })?;
        let formula = self.formula.get_or_insert_with(String::new);
        formula
            .try_reserve(text.len())
            .map_err(|source| allocation("selected worksheet formula", source))?;
        formula.push_str(text);
        Ok(())
    }
}

fn append_bounded(
    target: &mut String,
    bytes: &mut usize,
    characters: &mut usize,
    text: &str,
    max_bytes: usize,
    max_characters: usize,
    resource: &'static str,
) -> Result<()> {
    *bytes = bytes
        .checked_add(text.len())
        .filter(|length| *length <= max_bytes)
        .ok_or_else(|| invalid(format!("{resource} is too large")))?;
    *characters = characters
        .checked_add(text.chars().count())
        .filter(|length| *length <= max_characters)
        .ok_or_else(|| invalid(format!("{resource} exceeds {max_characters} characters")))?;
    target
        .try_reserve(text.len())
        .map_err(|source| allocation(resource, source))?;
    target.push_str(text);
    Ok(())
}

/// Where [`Scanner`] is relative to the `worksheet` root:
///
/// ```text
/// Prolog --worksheet start tag--> Open
/// Prolog --worksheet empty-element tag--> Closed
/// Prolog --any other top-level element--> refused
/// Open --root end tag--> Closed
/// Open | Closed --top-level element--> refused (multiple roots)
/// ```
///
/// Text, comments, declarations and other top-level events are refused or
/// accepted by the markup-compatibility stream before they reach the scanner.
/// When the root's attributes record an ineligibility reason, the root frame
/// is not pushed and the phase stays `Open`; the scan stops there and
/// [`Scanner::finish`] reports the reason. Otherwise end of input is accepted
/// only in `Closed` with no open element.
#[derive(Clone, Copy, Debug)]
enum RootPhase {
    Prolog,
    Open,
    Closed,
}

#[derive(Debug)]
struct Scanner<'a> {
    requested: Rect,
    targets: Option<&'a [Address]>,
    /// Whether this scan admits the inert worksheet children and row spans
    /// (see [`Scanner::new`]).
    admit_inert: bool,
    stack: Vec<Frame>,
    row: Option<(u32, u32)>,
    previous_row: u32,
    root: RootPhase,
    seen_dimension: bool,
    seen_sheet_format: bool,
    sheet_data: SheetDataStage,
    seen_merge_cells: bool,
    merge_count: Option<u32>,
    merges: Vec<Rect>,
    pending_cell: Option<PendingCell>,
    numeric_value_scratch: String,
    selected: Vec<SelectedRecord>,
    selected_count: usize,
    dependencies: SelectedDependencies,
    not_eligible: Option<NotEligibleReason>,
}

impl<'a> Scanner<'a> {
    /// Build a scanner for a rectangle or for sorted targets.
    ///
    /// Read scans (no targets) admit the children the materialized parser
    /// does not interpret for cells: a `sheetViews` or `pageMargins`
    /// subtree, a `sheetFormatPr` whose attributes it would read without a
    /// repair, and a row's `spans` hint. Target scans verify an edit's output
    /// and keep the original slice, so a commit never depends on the stream
    /// validating markup the full verifier would only skip.
    fn new(requested: Rect, targets: Option<&'a [Address]>) -> Self {
        Self {
            requested,
            targets,
            admit_inert: targets.is_none(),
            stack: Vec::new(),
            row: None,
            previous_row: 0,
            root: RootPhase::Prolog,
            seen_dimension: false,
            seen_sheet_format: false,
            sheet_data: SheetDataStage::Before,
            seen_merge_cells: false,
            merge_count: None,
            merges: Vec::new(),
            pending_cell: None,
            numeric_value_scratch: String::new(),
            selected: Vec::new(),
            selected_count: 0,
            dependencies: SelectedDependencies::default(),
            not_eligible: None,
        }
    }

    fn finish(self) -> Result<(RangeScanOutcome, Option<Rect>)> {
        if let Some(reason) = self.not_eligible {
            return Ok((RangeScanOutcome::NotEligible(reason), None));
        }
        let root_closed = match self.root {
            RootPhase::Closed => true,
            RootPhase::Prolog | RootPhase::Open => false,
        };
        if !root_closed || !self.stack.is_empty() {
            return Err(invalid(
                "worksheet XML has an incomplete SpreadsheetML worksheet root",
            ));
        }
        if !self.sheet_data.seen() {
            return Err(invalid("worksheet XML is missing required sheetData"));
        }
        if self.selected_count != self.selected.len() {
            return Err(invalid(
                "selected worksheet record count lost synchronization",
            ));
        }
        if (self.seen_merge_cells && self.merges.is_empty())
            || self
                .merge_count
                .is_some_and(|count| usize::try_from(count).ok() != Some(self.merges.len()))
        {
            // Repaired and recorded by the materialized parser.
            return Ok((
                RangeScanOutcome::NotEligible(NotEligibleReason::MergeSemantics),
                None,
            ));
        }
        let index = crate::merge::Index::new(self.merges)?;
        let covering_merge = if self.requested.rows() == 1 && self.requested.columns() == 1 {
            let address = self.requested.start();
            index
                .containing(address)
                .filter(|range| range.start() != address)
        } else {
            None
        };
        let target_shared_string_index = (self.selected.len() == 1)
            .then(|| match &self.selected[0].payload {
                SelectedPayload::Cell(_) => None,
                SelectedPayload::SharedString(index) => Some(*index),
            })
            .flatten();
        let mut dependencies = self.dependencies;
        dependencies.target_shared_string_index = target_shared_string_index;
        Ok((
            RangeScanOutcome::Eligible(SelectedCells {
                cells: self.selected,
                dependencies,
            }),
            covering_merge,
        ))
    }

    /// Consume one selected semantic event and say whether the stream is
    /// still needed.
    ///
    /// The answer is [`ActiveFlow::Stop`] from the moment an ineligibility
    /// reason is recorded. The verdict cannot change after that —
    /// [`Self::mark`] keeps the first reason and [`Self::finish`] returns it
    /// without looking at any other state — and the caller is required to
    /// re-read the worksheet through the materialized parser, so the remaining
    /// events would only duplicate work that parser is about to do. Failures
    /// raised while the marking event itself is being processed are returned
    /// from this call and still outrank the verdict.
    fn event(&mut self, event: &SemanticEvent<'_>) -> Result<ActiveFlow> {
        // Defensive: a stream that keeps delivering events after a stop must
        // not restart the scan, and must not re-ask worksheet-structure
        // questions from state frozen at the mark.
        if self.not_eligible.is_some() {
            return Ok(ActiveFlow::Stop);
        }
        self.dispatch(event)?;
        Ok(if self.not_eligible.is_some() {
            ActiveFlow::Stop
        } else {
            ActiveFlow::Continue
        })
    }

    fn dispatch(&mut self, event: &SemanticEvent<'_>) -> Result<()> {
        match event {
            SemanticEvent::Start(element) => self.start(element, false),
            SemanticEvent::Empty(element) => self.start(element, true),
            SemanticEvent::End(element) => self.end(element),
            // The materialized parser refuses CDATA and references inside
            // `sheetFormatPr`; it owns that refusal.
            SemanticEvent::CData(_) | SemanticEvent::GeneralRef(_)
                if self.stack.last() == Some(&Frame::SheetFormat) =>
            {
                self.mark(NotEligibleReason::UnsupportedStructure);
                Ok(())
            },
            SemanticEvent::Text(text) | SemanticEvent::CData(text) => {
                self.text(&xml_text(text.text())?)
            },
            SemanticEvent::GeneralRef(reference) if self.in_payload() => {
                self.general_reference(reference)
            },
            SemanticEvent::GeneralRef(reference)
                if self.stack.last() == Some(&Frame::Dimension) =>
            {
                self.general_reference(reference)
            },
            SemanticEvent::GeneralRef(_) if self.in_merge() => {
                self.mark(NotEligibleReason::MergeSemantics);
                Ok(())
            },
            SemanticEvent::GeneralRef(_) => Ok(()),
            SemanticEvent::Comment(_) | SemanticEvent::Decl(_) => Ok(()),
            _ => Ok(()),
        }
    }

    fn start(&mut self, element: &SemanticElement<'_>, empty: bool) -> Result<()> {
        if self.stack.is_empty() {
            match self.root {
                RootPhase::Prolog => {},
                RootPhase::Open | RootPhase::Closed => {
                    return Err(invalid("worksheet XML has multiple worksheet roots"));
                },
            }
            if !is_spreadsheetml_element(element, "worksheet") {
                return Err(invalid(
                    "worksheet XML must have one SpreadsheetML worksheet root",
                ));
            }
            self.root = RootPhase::Open;
            self.validate_attributes(element, &[], false)?;
            if empty {
                self.root = RootPhase::Closed;
            } else if self.not_eligible.is_none() {
                self.push(Frame::Worksheet)?;
            }
            return Ok(());
        }

        let parent = *self
            .stack
            .last()
            .ok_or_else(|| invalid("selected worksheet parser lost its parent context"))?;
        let frame = match parent {
            Frame::Worksheet => self.start_worksheet_child(element)?,
            Frame::Dimension => self.start_dimension_child(element)?,
            Frame::SheetData => self.start_sheet_data_child(element)?,
            Frame::MergeCells => self.start_merge_cells_child(element)?,
            Frame::MergeCell => self.start_merge_cell_child(element)?,
            Frame::Row => self.start_row_child(element)?,
            Frame::Cell => self.start_cell_child(element)?,
            Frame::Formula | Frame::Value | Frame::InlineText => {
                if is_merge_markup(element) {
                    return Err(invalid(
                        "worksheet merge markup appears outside its schema context",
                    ));
                }
                self.mark(NotEligibleReason::UnsupportedStructure);
                None
            },
            Frame::Inline => self.start_inline_child(element)?,
            Frame::SheetFormat => {
                // A leaf property with a child element is refused by the
                // materialized parser, which owns that refusal.
                self.mark(NotEligibleReason::UnsupportedStructure);
                None
            },
            Frame::Inert => {
                if is_merge_markup(element) {
                    return Err(invalid(
                        "worksheet merge markup appears outside its schema context",
                    ));
                }
                Some(Frame::Inert)
            },
        };
        if let Some(frame) = frame {
            if empty {
                self.finish_empty(frame)
            } else if self.not_eligible.is_none() {
                self.push(frame)
            } else {
                Ok(())
            }
        } else {
            Ok(())
        }
    }

    fn start_worksheet_child(&mut self, element: &SemanticElement<'_>) -> Result<Option<Frame>> {
        if is_spreadsheetml_element(element, "dimension") {
            return self.start_dimension(element);
        }
        if is_spreadsheetml_element(element, "sheetData") {
            if !self.sheet_data.enter() {
                return Err(invalid("worksheet has duplicate sheetData"));
            }
            self.validate_attributes(element, &[], false)?;
            return Ok(Some(Frame::SheetData));
        }
        if is_spreadsheetml_element(element, "mergeCells") {
            if self.validate_merge_cells_placement()? {
                self.seen_merge_cells = true;
                return self.start_merge_cells(element);
            }
            self.mark(NotEligibleReason::MergeSemantics);
            return Ok(None);
        }
        if is_spreadsheetml_element(element, "mergeCell") {
            return Err(invalid(
                "worksheet merge markup appears outside its schema context",
            ));
        }
        let local = element.expanded_name.local_name.as_str();
        if self.sheet_data == SheetDataStage::MergeWindow
            && is_spreadsheetml_element(element, local)
            && merge_successor(local.as_bytes())
        {
            self.sheet_data.successor();
        }
        if self.admit_inert {
            if is_spreadsheetml_element(element, "sheetViews")
                || is_spreadsheetml_element(element, "pageMargins")
            {
                return Ok(Some(Frame::Inert));
            }
            if is_spreadsheetml_element(element, "sheetFormatPr") {
                return Ok(self.start_sheet_format(element));
            }
        }
        if is_spreadsheetml_element(element, "cols") || is_spreadsheetml_element(element, "col") {
            self.mark(NotEligibleReason::Styles);
        } else {
            self.mark(NotEligibleReason::UnsupportedStructure);
        }
        Ok(None)
    }

    /// Admit a `sheetFormatPr` the materialized parser would read without a
    /// repair or a refusal; defer any other one to that parser.
    ///
    /// The parser refuses a duplicate element and malformed attribute
    /// values, and repairs an element placed after the cell data or values
    /// outside their domains. Namespaced attributes are extension values it
    /// does not interpret; `x14ac:dyDescent` is validated by the extension
    /// observer of this stream exactly as the parser's extension capture
    /// validates it.
    fn start_sheet_format(&mut self, element: &SemanticElement<'_>) -> Option<Frame> {
        if self.seen_sheet_format || self.sheet_data.seen() {
            self.mark(NotEligibleReason::UnsupportedStructure);
            return None;
        }
        self.seen_sheet_format = true;
        if !regular_sheet_format(element) {
            self.mark(NotEligibleReason::UnsupportedStructure);
            return None;
        }
        Some(Frame::SheetFormat)
    }

    /// A misplaced, repeated, or unusable `dimension` is repaired and
    /// recorded by the materialized parser; this scanner
    /// never repairs, so it defers such a worksheet.
    fn start_dimension(&mut self, element: &SemanticElement<'_>) -> Result<Option<Frame>> {
        if self.sheet_data.seen() || self.seen_dimension {
            self.mark(NotEligibleReason::UnsupportedStructure);
            return Ok(None);
        }
        self.seen_dimension = true;
        self.validate_attributes(element, &["ref"], false)?;
        if unqualified_attribute(element, "ref")
            .is_none_or(|reference| Rect::from_a1(reference).is_err())
        {
            self.mark(NotEligibleReason::UnsupportedStructure);
            return Ok(None);
        }
        if self.not_eligible.is_some() {
            Ok(None)
        } else {
            Ok(Some(Frame::Dimension))
        }
    }

    fn start_dimension_child(&mut self, element: &SemanticElement<'_>) -> Result<Option<Frame>> {
        if is_merge_markup(element) {
            return Err(invalid(
                "worksheet merge markup appears outside its schema context",
            ));
        }
        self.mark(NotEligibleReason::UnsupportedStructure);
        Ok(None)
    }

    fn start_sheet_data_child(&mut self, element: &SemanticElement<'_>) -> Result<Option<Frame>> {
        if is_spreadsheetml_element(element, "row") {
            self.start_row(element)
        } else {
            if is_merge_markup(element) {
                return Err(invalid(
                    "worksheet merge markup appears outside its schema context",
                ));
            }
            self.mark(NotEligibleReason::UnsupportedStructure);
            Ok(None)
        }
    }

    fn start_row_child(&mut self, element: &SemanticElement<'_>) -> Result<Option<Frame>> {
        if is_spreadsheetml_element(element, "c") {
            return self.start_cell(element);
        }
        if is_merge_markup(element) {
            return Err(invalid(
                "worksheet merge markup appears outside its schema context",
            ));
        }
        self.mark(NotEligibleReason::UnsupportedStructure);
        Ok(None)
    }

    fn start_cell_child(&mut self, element: &SemanticElement<'_>) -> Result<Option<Frame>> {
        if is_spreadsheetml_element(element, "f") {
            self.start_formula(element)?;
            return Ok(Some(Frame::Formula));
        }
        if is_spreadsheetml_element(element, "v") {
            self.validate_attributes(element, &[], false)?;
            let cell = self
                .pending_cell
                .as_mut()
                .ok_or_else(|| invalid("worksheet value outside a cell"))?;
            if cell.saw_value {
                return Err(invalid("duplicate worksheet cell value"));
            }
            cell.saw_value = true;
            return Ok(Some(Frame::Value));
        }
        if is_spreadsheetml_element(element, "is") {
            self.validate_attributes(element, &[], false)?;
            let cell = self
                .pending_cell
                .as_mut()
                .ok_or_else(|| invalid("inline string outside a worksheet cell"))?;
            if cell.saw_inline {
                return Err(invalid("duplicate worksheet inline string"));
            }
            cell.saw_inline = true;
            return Ok(Some(Frame::Inline));
        }
        if is_merge_markup(element) {
            return Err(invalid(
                "worksheet merge markup appears outside its schema context",
            ));
        }
        self.mark(NotEligibleReason::UnsupportedStructure);
        Ok(None)
    }

    fn start_merge_cells(&mut self, element: &SemanticElement<'_>) -> Result<Option<Frame>> {
        self.validate_attributes(element, &["count"], false)?;
        self.merge_count = unqualified_attribute(element, "count")
            .map(|value| {
                value.parse::<u32>().map_err(|_source| {
                    invalid(format!("invalid worksheet merged-range count '{value}'"))
                })
            })
            .transpose()?;
        if self.not_eligible.is_some() {
            return Ok(None);
        }
        Ok(Some(Frame::MergeCells))
    }

    /// Whether `mergeCells` sits where the schema puts it. A duplicate is
    /// fatal; a misplaced one is repaired and recorded by the materialized
    /// parser, so the caller defers the worksheet.
    fn validate_merge_cells_placement(&self) -> Result<bool> {
        if self.seen_merge_cells {
            return Err(invalid("worksheet has duplicate mergeCells elements"));
        }
        Ok(self.sheet_data == SheetDataStage::MergeWindow)
    }

    fn start_merge_cells_child(&mut self, element: &SemanticElement<'_>) -> Result<Option<Frame>> {
        if is_spreadsheetml_element(element, "mergeCell") {
            return self.start_merge_cell(element);
        }
        if is_merge_markup(element) {
            return Err(invalid("worksheet mergeCells has an unmodeled child"));
        }
        self.mark(NotEligibleReason::MergeSemantics);
        Ok(None)
    }

    fn start_merge_cell(&mut self, element: &SemanticElement<'_>) -> Result<Option<Frame>> {
        self.validate_attributes(element, &["ref"], false)?;
        if self.merges.len() >= MAX_MERGED_RANGES {
            self.merges.clear();
            self.mark(NotEligibleReason::MergeSemantics);
            return Ok(None);
        }
        let reference = unqualified_attribute(element, "ref")
            .ok_or_else(|| invalid("worksheet mergeCell is missing ref"))?;
        let range = Rect::from_a1(reference)
            .map_err(|error| invalid(format!("invalid merged range '{reference}': {error}")))?;
        if range.rows() == 1 && range.columns() == 1 {
            return Err(invalid(format!(
                "worksheet merged range '{reference}' contains only one cell"
            )));
        }
        if self.not_eligible.is_some() {
            return Ok(None);
        }
        self.merges
            .try_reserve(1)
            .map_err(|source| allocation("selected worksheet merged ranges", source))?;
        self.merges.push(range);
        Ok(Some(Frame::MergeCell))
    }

    fn start_merge_cell_child(&mut self, _element: &SemanticElement<'_>) -> Result<Option<Frame>> {
        self.mark(NotEligibleReason::MergeSemantics);
        Ok(None)
    }

    fn start_inline_child(&mut self, element: &SemanticElement<'_>) -> Result<Option<Frame>> {
        if is_spreadsheetml_element(element, "t") {
            self.validate_attributes(element, &[], false)?;
            let cell = self
                .pending_cell
                .as_mut()
                .ok_or_else(|| invalid("inline text outside a worksheet cell"))?;
            // A rich `<r>` marks the worksheet not eligible and is not
            // tracked, so only a repeated simple `<t>` is refused here.
            if cell.saw_inline_simple {
                return Err(invalid("inline string mixes or duplicates text"));
            }
            cell.saw_inline_simple = true;
            return Ok(Some(Frame::InlineText));
        }
        if is_spreadsheetml_element(element, "r") {
            self.mark(NotEligibleReason::RichInlineText);
        } else {
            if is_merge_markup(element) {
                return Err(invalid(
                    "worksheet merge markup appears outside its schema context",
                ));
            }
            self.mark(NotEligibleReason::UnsupportedStructure);
        }
        Ok(None)
    }

    fn start_row(&mut self, element: &SemanticElement<'_>) -> Result<Option<Frame>> {
        if unqualified_attribute(element, "s").is_some()
            || unqualified_attribute(element, "customFormat").is_some()
        {
            self.mark(NotEligibleReason::Styles);
        }
        // `spans` is an optimization hint the materialized parser never reads.
        let allowed: &[&str] = if self.admit_inert {
            &["r", "spans"]
        } else {
            &["r"]
        };
        self.validate_attributes(element, allowed, true)?;
        let number = match unqualified_attribute(element, "r") {
            Some(value) => parse_one_based_row(value)?,
            None => self
                .previous_row
                .checked_add(1)
                .filter(|value| *value <= litchi_sheet::ROWS)
                .ok_or_else(|| invalid("inferred worksheet row exceeds the spreadsheet grid"))?,
        };
        if self.previous_row != 0 {
            if number < self.previous_row {
                self.mark(NotEligibleReason::Ordering);
                return Ok(None);
            }
            if number == self.previous_row {
                // Repaired last-wins by the materialized parser.
                self.mark(NotEligibleReason::Ordering);
                return Ok(None);
            }
        }
        self.previous_row = number;
        self.row = Some((number, 0));
        if self.not_eligible.is_some() {
            Ok(None)
        } else {
            Ok(Some(Frame::Row))
        }
    }

    fn start_cell(&mut self, element: &SemanticElement<'_>) -> Result<Option<Frame>> {
        self.validate_attributes(element, &["r", "t", "s"], false)?;
        if let Some(style) = unqualified_attribute(element, "s") {
            let Some(style) = style.parse::<u32>().ok() else {
                self.mark(NotEligibleReason::Styles);
                return Ok(None);
            };
            if style > MAX_CELL_STYLE {
                self.mark(NotEligibleReason::Styles);
                return Ok(None);
            }
            self.dependencies.max_direct_style_index = Some(
                self.dependencies
                    .max_direct_style_index
                    .map_or(style, |current| current.max(style)),
            );
        }
        let (row, last_column) = self
            .row
            .ok_or_else(|| invalid("worksheet cell outside a row"))?;
        let column = match unqualified_attribute(element, "r") {
            Some(reference) => {
                let (reference_row, column) = parse_a1(reference)?;
                if reference_row != row {
                    return Err(invalid(format!(
                        "cell reference '{reference}' does not belong to row {row}"
                    )));
                }
                column
            },
            None => last_column
                .checked_add(1)
                .filter(|value| *value <= litchi_sheet::COLUMNS)
                .ok_or_else(|| invalid("inferred worksheet column exceeds the grid"))?,
        };
        if last_column != 0 {
            if column < last_column {
                self.mark(NotEligibleReason::Ordering);
                return Ok(None);
            }
            if column == last_column {
                return Err(invalid(format!(
                    "duplicate worksheet cell at row {row}, column {column}"
                )));
            }
        }
        self.row = Some((row, column));

        let kind = CellKind::from_attribute(unqualified_attribute(element, "t"));
        match kind {
            CellKind::Date | CellKind::Unknown => self.mark(NotEligibleReason::UnsupportedCellType),
            CellKind::Untyped
            | CellKind::Numeric
            | CellKind::Boolean
            | CellKind::Error
            | CellKind::String
            | CellKind::InlineString
            | CellKind::SharedString => {},
        }
        if self.not_eligible.is_some() {
            return Ok(None);
        }
        let address = Address::at(row - 1, column - 1)
            .map_err(|_error| invalid("worksheet cell address exceeds the grid"))?;
        let value = if kind.uses_numeric_value_scratch() {
            let mut value = std::mem::take(&mut self.numeric_value_scratch);
            value.clear();
            value
        } else {
            String::new()
        };
        self.pending_cell = Some(PendingCell::new(address, kind, value));
        Ok(Some(Frame::Cell))
    }

    fn start_formula(&mut self, element: &SemanticElement<'_>) -> Result<()> {
        self.validate_attributes(element, &["t", "ref", "si", "bx"], false)?;
        if matches!(
            self.pending_cell.as_ref().map(|cell| cell.kind),
            Some(CellKind::SharedString)
        ) {
            self.mark(NotEligibleReason::FormulaSemantics);
        }
        let formula_type = unqualified_attribute(element, "t").unwrap_or("normal");
        if let Some(reference) = unqualified_attribute(element, "ref") {
            FormulaRange::parse(reference)?;
        }
        if let Some(index) = unqualified_attribute(element, "si") {
            index
                .parse::<u32>()
                .map_err(|_source| invalid(format!("invalid shared formula index '{index}'")))?;
            self.mark(NotEligibleReason::FormulaSemantics);
        }
        if let Some(bx) = unqualified_attribute(element, "bx") {
            if !matches!(bx, "0" | "1" | "true" | "false") {
                return Err(invalid(format!("invalid formula bx '{bx}'")));
            }
            if matches!(bx, "1" | "true") {
                return Err(invalid("Office requires formula bx to be false"));
            }
        }
        match formula_type {
            "normal" => {},
            "array" | "dataTable" | "shared" => self.mark(NotEligibleReason::FormulaSemantics),
            _ => self.mark(NotEligibleReason::FormulaSemantics),
        }
        if self.not_eligible.is_some() {
            return Ok(());
        }
        let cell = self
            .pending_cell
            .as_mut()
            .ok_or_else(|| invalid("worksheet formula outside a cell"))?;
        if cell.formula.is_some() {
            return Err(invalid("duplicate worksheet formula"));
        }
        cell.formula = Some(String::new());
        Ok(())
    }

    fn end(&mut self, element: &litchi_ooxml_common::mce::SemanticEnd<'_>) -> Result<()> {
        let frame = self
            .stack
            .pop()
            .ok_or_else(|| invalid("worksheet XML has an unexpected end"))?;
        if !matches_frame(frame, element) {
            return Err(invalid("worksheet XML has an unexpected semantic end"));
        }
        match frame {
            Frame::Worksheet => self.root = RootPhase::Closed,
            Frame::Dimension => {},
            Frame::SheetData => {},
            Frame::MergeCells => self.finish_merge_cells(),
            Frame::MergeCell => {},
            Frame::Row => self.finish_row()?,
            Frame::Cell => self.finish_cell()?,
            Frame::Formula
            | Frame::Value
            | Frame::InlineText
            | Frame::Inline
            | Frame::SheetFormat
            | Frame::Inert => {},
        }
        Ok(())
    }

    fn finish_empty(&mut self, frame: Frame) -> Result<()> {
        match frame {
            Frame::Worksheet => self.root = RootPhase::Closed,
            Frame::Dimension => {},
            Frame::SheetData => {},
            Frame::MergeCells => self.finish_merge_cells(),
            Frame::MergeCell => {},
            Frame::Row => self.finish_row()?,
            Frame::Cell => self.finish_cell()?,
            Frame::Formula
            | Frame::Value
            | Frame::InlineText
            | Frame::Inline
            | Frame::SheetFormat
            | Frame::Inert => {},
        }
        Ok(())
    }

    fn finish_row(&mut self) -> Result<()> {
        if self.pending_cell.is_some() {
            return Err(invalid("unterminated worksheet cell"));
        }
        self.row = None;
        Ok(())
    }

    /// An empty `mergeCells` or a count disagreeing with its records is
    /// repaired and recorded by the materialized parser; this scanner defers the worksheet.
    fn finish_merge_cells(&mut self) {
        if self.merges.is_empty()
            || self
                .merge_count
                .is_some_and(|count| usize::try_from(count).ok() != Some(self.merges.len()))
        {
            self.mark(NotEligibleReason::MergeSemantics);
        }
    }

    fn finish_cell(&mut self) -> Result<()> {
        let mut cell = self
            .pending_cell
            .take()
            .ok_or_else(|| invalid("missing worksheet cell"))?;
        let address = cell.address;
        let selected = self.targets.map_or_else(
            || self.requested.contains(address),
            |targets| targets.binary_search(&address).is_ok(),
        );
        let effective_inline = cell.saw_inline || matches!(cell.kind, CellKind::InlineString);
        if effective_inline && cell.saw_value {
            return Err(invalid(
                "worksheet cell contains both inline text and a value",
            ));
        }
        if effective_inline && !matches!(cell.kind, CellKind::Untyped | CellKind::InlineString) {
            return Err(invalid("inline string has a non-inline cell type"));
        }
        let formula = if let Some(formula) = cell.formula.take() {
            if effective_inline {
                return Err(invalid("formula cell cannot contain an inline string"));
            }
            if formula.trim().is_empty() || formula.trim_start().starts_with('=') {
                // The materialized parser repairs and records an empty
                // expression or a leading '='; this
                // scanner never repairs.
                self.mark(NotEligibleReason::FormulaSemantics);
                return Ok(());
            }
            let formula = Formula::new(formula.clone())?;
            Some((formula.text().to_owned(), formula))
        } else {
            None
        };
        if cell.saw_value && !regular_lexical(cell.kind, &cell.value) {
            // The materialized parser repairs and records a malformed value
            // lexical; this scanner never repairs.
            self.mark(NotEligibleReason::IrregularValue);
            return Ok(());
        }
        let shared_string_index =
            if formula.is_none() && matches!(cell.kind, CellKind::SharedString) && cell.saw_value {
                let Some(index) = cell.value.trim().parse::<u32>().ok() else {
                    self.mark(NotEligibleReason::SharedStrings);
                    return Ok(());
                };
                self.dependencies.max_shared_string_index = Some(
                    self.dependencies
                        .max_shared_string_index
                        .map_or(index, |current| current.max(index)),
                );
                Some(index)
            } else {
                None
            };
        if let Some(index) = shared_string_index {
            if selected {
                self.retain_selected(SelectedRecord {
                    address,
                    payload: SelectedPayload::SharedString(index),
                })?;
            }
            return Ok(());
        }
        if !selected
            && !effective_inline
            && formula.is_none()
            && cell.kind.uses_numeric_value_scratch()
        {
            if cell.saw_value && !cell.value.trim().is_empty() {
                Number::validate_lexical(&cell.value)?;
            }
            self.recycle_numeric_value(cell);
            return Ok(());
        }
        let inline = if effective_inline {
            if formula.is_some() {
                return Err(invalid("formula cell cannot contain an inline string"));
            }
            let value = decode_spreadsheet_text(&cell.inline)?;
            if value.chars().count() > MAX_CELL_CHARACTERS {
                return Err(invalid(format!(
                    "inline string exceeds {MAX_CELL_CHARACTERS} characters"
                )));
            }
            Some(value)
        } else {
            None
        };
        let value = if cell.saw_value {
            Some(parse_value(cell.kind, &cell.value)?)
        } else {
            None
        };
        let semantic = if let Some((formula_text, _formula)) = formula {
            let cached = value.flatten().map(Cache::stored);
            Cell::Formula(Formula::parsed(formula_text, Kind::Scalar, cached))
        } else if let Some(inline) = inline {
            Cell::Value(Value::Text(inline.into()))
        } else if let Some(value) = value.flatten() {
            Cell::Value(value)
        } else if matches!(cell.kind, CellKind::String) {
            Cell::Value(Value::Text(Text::from("")))
        } else {
            Cell::Empty
        };
        if selected {
            self.retain_selected(SelectedRecord {
                address,
                payload: SelectedPayload::Cell(semantic),
            })?;
        }
        self.recycle_numeric_value(cell);
        Ok(())
    }

    fn recycle_numeric_value(&mut self, cell: PendingCell) {
        if cell.kind.uses_numeric_value_scratch() && cell.value.capacity() <= MAX_CELL_CHARACTERS {
            self.numeric_value_scratch = cell.value;
        }
    }

    fn retain_selected(&mut self, record: SelectedRecord) -> Result<()> {
        self.selected_count = self
            .selected_count
            .checked_add(1)
            .ok_or_else(|| invalid("selected worksheet record count overflow"))?;
        self.selected
            .try_reserve(1)
            .map_err(|source| allocation("selected worksheet range records", source))?;
        self.selected.push(record);
        Ok(())
    }

    fn text(&mut self, text: &str) -> Result<()> {
        let Some(frame) = self.stack.last().copied() else {
            return Err(invalid("worksheet text appears outside its root"));
        };
        match frame {
            Frame::Formula => self
                .pending_cell
                .as_mut()
                .ok_or_else(|| invalid("worksheet formula text outside a cell"))?
                .append_formula(text),
            Frame::Value => self
                .pending_cell
                .as_mut()
                .ok_or_else(|| invalid("worksheet value text outside a cell"))?
                .append_value(text),
            Frame::InlineText => self
                .pending_cell
                .as_mut()
                .ok_or_else(|| invalid("worksheet inline text outside a cell"))?
                .append_inline(text),
            Frame::MergeCells | Frame::MergeCell => {
                if text.trim().is_empty() {
                    Ok(())
                } else {
                    self.mark(NotEligibleReason::MergeSemantics);
                    Ok(())
                }
            },
            // Text inside `sheetFormatPr` is refused by the materialized
            // parser, which owns that refusal.
            Frame::SheetFormat => {
                if !text.trim().is_empty() {
                    self.mark(NotEligibleReason::UnsupportedStructure);
                }
                Ok(())
            },
            // The materialized parser reads no text in an unmodelled subtree.
            Frame::Inert => Ok(()),
            Frame::Worksheet
            | Frame::Dimension
            | Frame::SheetData
            | Frame::Row
            | Frame::Cell
            | Frame::Inline => {
                if text.trim().is_empty() {
                    Ok(())
                } else {
                    self.mark(NotEligibleReason::UnsupportedStructure);
                    Ok(())
                }
            },
        }
    }

    fn general_reference(
        &mut self,
        reference: &litchi_ooxml_common::mce::SemanticGeneralRef<'_>,
    ) -> Result<()> {
        let name = reference.name.as_ref();
        let Some(token_bytes) = name.len().checked_add(2) else {
            self.mark(NotEligibleReason::GeneralReference);
            return Ok(());
        };
        if !name.is_ascii() || token_bytes > MAX_GENERAL_REFERENCE_TOKEN_BYTES {
            self.mark(NotEligibleReason::GeneralReference);
            return Ok(());
        }
        if matches!(self.stack.last(), Some(Frame::InlineText)) && name.starts_with(b"#") {
            self.mark(NotEligibleReason::GeneralReference);
            return Ok(());
        }
        let Ok(name) = std::str::from_utf8(name) else {
            self.mark(NotEligibleReason::GeneralReference);
            return Ok(());
        };
        let reference = BytesRef::new(name);
        let decoded = litchi_ooxml_common::xml::decode_xml_reference(&reference)?;
        if name.starts_with('#') && decoded.chars().any(|character| !is_xml_char(character)) {
            self.mark(NotEligibleReason::GeneralReference);
            return Ok(());
        }
        self.text(&decoded)
    }

    fn in_payload(&self) -> bool {
        matches!(
            self.stack.last(),
            Some(Frame::Formula | Frame::Value | Frame::InlineText)
        )
    }

    fn in_merge(&self) -> bool {
        matches!(
            self.stack.last(),
            Some(Frame::MergeCells | Frame::MergeCell)
        )
    }

    fn validate_attributes(
        &mut self,
        element: &SemanticElement<'_>,
        allowed: &[&str],
        allow_x14ac: bool,
    ) -> Result<()> {
        let mut seen = [false; 4];
        for attribute in &element.attributes {
            let namespace = attribute.expanded_name.namespace.as_bytes();
            let local = attribute.expanded_name.local_name.as_str();
            if namespace.is_empty() {
                if let Some(index) = allowed.iter().position(|name| *name == local) {
                    if seen[index] {
                        return Err(invalid(format!("duplicate worksheet attribute '{local}'")));
                    }
                    seen[index] = true;
                } else {
                    self.mark(NotEligibleReason::UnsupportedStructure);
                }
            } else if !(allow_x14ac && namespace == X14AC_NAMESPACE && local == "dyDescent") {
                self.mark(NotEligibleReason::UnsupportedStructure);
            }
        }
        Ok(())
    }

    fn push(&mut self, frame: Frame) -> Result<()> {
        if self.stack.len() >= MAX_XML_DEPTH {
            return Err(invalid(format!(
                "worksheet XML exceeds {MAX_XML_DEPTH} levels"
            )));
        }
        self.stack
            .try_reserve(1)
            .map_err(|source| allocation("selected worksheet element stack", source))?;
        self.stack.push(frame);
        Ok(())
    }

    fn mark(&mut self, reason: NotEligibleReason) {
        if self.not_eligible.is_none() {
            self.not_eligible = Some(reason);
        }
    }
}

/// Whether a `<v>` lexical is one the materialized parser reads without a
/// repair; see [`NotEligibleReason::IrregularValue`].
fn regular_lexical(kind: CellKind, value: &str) -> bool {
    match kind {
        CellKind::Untyped | CellKind::Numeric => {
            value.trim().is_empty() || Number::validate_lexical(value).is_ok()
        },
        CellKind::Boolean => matches!(value.trim(), "1" | "0" | "true" | "false"),
        CellKind::String
        | CellKind::Error
        | CellKind::InlineString
        | CellKind::SharedString
        | CellKind::Date
        | CellKind::Unknown => true,
    }
}

/// Whether the materialized parser reads this `sheetFormatPr` without a
/// repair or a refusal: `defaultRowHeight` is present, and every unqualified
/// attribute is a modeled one whose value is in its checked domain.
fn regular_sheet_format(element: &SemanticElement<'_>) -> bool {
    let mut row_height = false;
    for attribute in &element.attributes {
        if !attribute.expanded_name.namespace.is_empty() {
            continue;
        }
        let value: &str = attribute.decoded_value.as_ref();
        let regular = match attribute.expanded_name.local_name.as_str() {
            "baseColWidth" => value
                .parse::<u32>()
                .is_ok_and(|value| u8::try_from(value).is_ok()),
            "defaultColWidth" => value
                .parse::<f64>()
                .is_ok_and(|value| crate::layout::Width::new(value).is_ok()),
            "defaultRowHeight" => {
                row_height = true;
                value
                    .parse::<f64>()
                    .is_ok_and(|value| crate::layout::Height::new(value).is_ok())
            },
            "outlineLevelRow" | "outlineLevelCol" => value
                .parse::<u32>()
                .is_ok_and(|value| crate::row::OutlineAt::from(value).resolve().is_ok()),
            "customHeight" | "zeroHeight" | "thickTop" | "thickBottom" => {
                matches!(value, "1" | "0" | "true" | "false")
            },
            _ => false,
        };
        if !regular {
            return false;
        }
    }
    row_height
}

fn parse_value(kind: CellKind, value: &str) -> Result<Option<Value>> {
    match kind {
        CellKind::Untyped | CellKind::Numeric => {
            if value.trim().is_empty() {
                Ok(None)
            } else {
                Number::new(value.to_owned().into_boxed_str())
                    .map(Value::Number)
                    .map(Some)
            }
        },
        CellKind::String => {
            let value = decode_spreadsheet_text(value)?;
            if value.chars().count() > MAX_CELL_CHARACTERS {
                return Err(invalid(format!(
                    "worksheet string exceeds {MAX_CELL_CHARACTERS} characters"
                )));
            }
            Ok(Some(Value::Text(value.into())))
        },
        CellKind::Boolean => match value.trim() {
            "1" | "true" => Ok(Some(Value::Bool(true))),
            "0" | "false" => Ok(Some(Value::Bool(false))),
            other => Err(invalid(format!("invalid worksheet boolean '{other}'"))),
        },
        CellKind::Error => Ok(Some(Value::Error(ErrorValue::parse(value)))),
        CellKind::InlineString => Err(invalid(
            "inline-string cell stores text in an is element, not v",
        )),
        CellKind::SharedString | CellKind::Date | CellKind::Unknown => {
            Err(invalid("unsupported worksheet cell value type"))
        },
    }
}

fn unqualified_attribute<'a>(element: &'a SemanticElement<'_>, local: &str) -> Option<&'a str> {
    element
        .attributes
        .iter()
        .find(|attribute| {
            attribute.expanded_name.namespace.is_empty()
                && attribute.expanded_name.local_name == local
        })
        .map(|attribute| attribute.decoded_value.as_ref())
}

fn is_spreadsheetml_element(element: &SemanticElement<'_>, local: &str) -> bool {
    (element.expanded_name.namespace.as_bytes() == SPREADSHEETML_NAMESPACE
        || element.expanded_name.namespace.as_bytes() == STRICT_SPREADSHEETML_NAMESPACE)
        && element.expanded_name.local_name == local
}

fn is_merge_markup(element: &SemanticElement<'_>) -> bool {
    is_spreadsheetml_element(element, "mergeCells")
        || is_spreadsheetml_element(element, "mergeCell")
}

fn matches_frame(frame: Frame, element: &litchi_ooxml_common::mce::SemanticEnd<'_>) -> bool {
    let local = element.expanded_name.local_name.as_str();
    let namespace = element.expanded_name.namespace.as_bytes();
    let expected = match frame {
        // Any element closes an inert frame: the stream has already matched
        // the end tag to its start, whatever the element is.
        Frame::Inert => return true,
        Frame::SheetFormat => "sheetFormatPr",
        Frame::Worksheet => "worksheet",
        Frame::Dimension => "dimension",
        Frame::SheetData => "sheetData",
        Frame::MergeCells => "mergeCells",
        Frame::MergeCell => "mergeCell",
        Frame::Row => "row",
        Frame::Cell => "c",
        Frame::Formula => "f",
        Frame::Value => "v",
        Frame::Inline => "is",
        Frame::InlineText => "t",
    };
    (namespace == SPREADSHEETML_NAMESPACE || namespace == STRICT_SPREADSHEETML_NAMESPACE)
        && local == expected
}

#[cfg(test)]
mod xml_envelope_tests {
    use std::io::Cursor;

    use litchi_ooxml_common::mce::{Capabilities, StreamLimits};
    use litchi_sheet::Rect;

    use super::{RangeScanOutcome, scan_range};

    /// Freezes how the range scanner treats what precedes, follows or replaces the
    /// `worksheet` root, one row per document shape.
    #[test]
    fn range_scan_envelope_matrix() {
        const DECLARATION: &str = r#"<?xml version="1.0" encoding="UTF-8"?>"#;
        const OPEN: &str =
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">"#;
        const EMPTY: &str =
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>"#;
        const CLOSE: &str = "</worksheet>";
        let root = format!(
            r#"{OPEN}<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>{CLOSE}"#
        );
        let rows: [(&str, String); 28] = [
            ("empty input", String::new()),
            ("whitespace only", " \n".to_owned()),
            ("declaration only", DECLARATION.to_owned()),
            ("empty-element root", EMPTY.to_owned()),
            ("start and end root", root.clone()),
            ("root then whitespace", format!("{root}\n ")),
            ("root then comment", format!("{root}<!--c-->")),
            (
                "root then processing instruction",
                format!("{root}<?pi x?>"),
            ),
            ("root then text", format!("{root}text")),
            ("root then a second identical root", format!("{root}{root}")),
            (
                "root then a foreign element, start form",
                format!("{root}<foreign></foreign>"),
            ),
            (
                "root then a foreign element, empty form",
                format!("{root}<foreign/>"),
            ),
            ("declaration after the root", format!("{root}{DECLARATION}")),
            (
                "two declarations",
                format!("{DECLARATION}{DECLARATION}{root}"),
            ),
            (
                "comment before the declaration",
                format!("<!--c-->{DECLARATION}{root}"),
            ),
            ("text before the root", format!("text{root}")),
            ("unterminated root", format!("{OPEN}<sheetData/>")),
            ("stray end tag", format!("{root}{CLOSE}")),
            ("DOCTYPE", format!("<!DOCTYPE worksheet>{root}")),
            (
                "top-level CDATA before the root",
                format!("<![CDATA[x]]>{root}"),
            ),
            (
                "top-level CDATA after the root",
                format!("{root}<![CDATA[x]]>"),
            ),
            (
                "one declaration then the root",
                format!("{DECLARATION}{root}"),
            ),
            (
                "empty-element root then a second root",
                format!("{EMPTY}{EMPTY}"),
            ),
            (
                "empty-element root then a start root",
                format!("{EMPTY}{root}"),
            ),
            ("root then an empty-element root", format!("{root}{EMPTY}")),
            ("root without sheetData", format!("{OPEN}{CLOSE}")),
            ("foreign root", "<other><sheetData/></other>".to_owned()),
            (
                "worksheet named directly under the root",
                format!("{OPEN}<worksheet></worksheet><sheetData/>{CLOSE}"),
            ),
        ];
        let expected: &[&str] = &[
            "Err(Mce { error: NonConformant(\"missing document root\"), prior_mce_error: None, raw_error: None, active_error: None })",
            "Err(Mce { error: NonConformant(\"missing document root\"), prior_mce_error: None, raw_error: None, active_error: None })",
            "Err(Mce { error: NonConformant(\"missing document root\"), prior_mce_error: None, raw_error: None, active_error: None })",
            "Err(Callback { raw_error: None, active_error: Some(Invalid(\"worksheet XML is missing required sheetData\")) })",
            "Eligible(1)",
            "Eligible(1)",
            "Eligible(1)",
            "Err(Mce { error: NonConformant(\"DTD and processing instructions are rejected\"), prior_mce_error: None, raw_error: None, active_error: None })",
            "Err(Mce { error: NonConformant(\"text outside document root\"), prior_mce_error: None, raw_error: None, active_error: None })",
            "Err(Mce { error: NonConformant(\"multiple roots\"), prior_mce_error: None, raw_error: None, active_error: None })",
            "Err(Mce { error: NonConformant(\"multiple roots\"), prior_mce_error: None, raw_error: None, active_error: None })",
            "Err(Mce { error: NonConformant(\"multiple roots\"), prior_mce_error: None, raw_error: None, active_error: None })",
            "Err(Mce { error: NonConformant(\"late XML declaration\"), prior_mce_error: None, raw_error: None, active_error: None })",
            "Err(Mce { error: NonConformant(\"late XML declaration\"), prior_mce_error: None, raw_error: None, active_error: None })",
            "Err(Mce { error: NonConformant(\"late XML declaration\"), prior_mce_error: None, raw_error: None, active_error: None })",
            "Err(Mce { error: NonConformant(\"text outside document root\"), prior_mce_error: None, raw_error: None, active_error: None })",
            "Err(Mce { error: NonConformant(\"unterminated XML\"), prior_mce_error: None, raw_error: None, active_error: None })",
            "Err(Mce { error: Xml(\"ill-formed document: close tag `</worksheet>` does not match any open tag\"), prior_mce_error: None, raw_error: None, active_error: None })",
            "Err(Mce { error: NonConformant(\"DTD and processing instructions are rejected\"), prior_mce_error: None, raw_error: None, active_error: None })",
            "Err(Mce { error: NonConformant(\"CDATA outside document root\"), prior_mce_error: None, raw_error: None, active_error: None })",
            "Err(Mce { error: NonConformant(\"CDATA outside document root\"), prior_mce_error: None, raw_error: None, active_error: None })",
            "Eligible(1)",
            "Err(Mce { error: NonConformant(\"multiple roots\"), prior_mce_error: None, raw_error: None, active_error: None })",
            "Err(Mce { error: NonConformant(\"multiple roots\"), prior_mce_error: None, raw_error: None, active_error: None })",
            "Err(Mce { error: NonConformant(\"multiple roots\"), prior_mce_error: None, raw_error: None, active_error: None })",
            "Err(Callback { raw_error: None, active_error: Some(Invalid(\"worksheet XML is missing required sheetData\")) })",
            "Err(Callback { raw_error: None, active_error: Some(Invalid(\"worksheet XML must have one SpreadsheetML worksheet root\")) })",
            "NotEligible(UnsupportedStructure)",
        ];
        let actual = rows
            .iter()
            .map(|(_, input)| {
                let mut cursor = Cursor::new(input.as_bytes());
                match scan_range(
                    &mut cursor,
                    &Capabilities::default(),
                    &StreamLimits::default(),
                    Rect::from_a1("A1:B2").expect("valid range"),
                ) {
                    Ok(RangeScanOutcome::Eligible(selected)) => {
                        format!("Eligible({})", selected.cells.len())
                    },
                    Ok(RangeScanOutcome::NotEligible(reason)) => {
                        format!("NotEligible({reason:?})")
                    },
                    Err(error) => format!("Err({error:?})"),
                }
            })
            .collect::<Vec<_>>();
        let listing = actual
            .iter()
            .map(|value| format!("    {value:?},\n"))
            .collect::<String>();
        assert_eq!(actual.len(), expected.len(), "actual rows:\n{listing}");
        for (((label, input), actual), expected) in rows.iter().zip(&actual).zip(expected) {
            assert_eq!(
                actual, expected,
                "{label}: {input:?}\nactual rows:\n{listing}"
            );
        }
    }
}
