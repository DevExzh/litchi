//! Formula evaluation engine shared across spreadsheet formats.
//!
//! This module provides a small, format-agnostic evaluation layer that works
//! on top of the unified `sheet` traits. It is intentionally conservative:
//! it prefers using cached values embedded in files and can be extended
//! over time to support more Excel semantics.

#![cfg_attr(docsrs, feature(doc_cfg))]

pub mod engine;
pub mod parser;

use self::engine::{ReferenceResolver, ResolvedName};
use self::parser::{RangeRef, parse_range_reference, parse_single_cell_reference};
use litchi_core::edit::RefusalKind;
use litchi_core::sheet::{
    Cell as _, CellValue, Error as SheetError, LimitKind, Result, WorkbookTrait, Worksheet as _,
};
use std::borrow::Cow;
use std::collections::HashMap;
#[cfg(feature = "web_functions")]
use std::error::Error;
use std::marker::PhantomData;
use std::panic::UnwindSafe;
use std::sync::{Mutex, MutexGuard, PoisonError, RwLock};

// A panic in one evaluation must not poison subsequent calls.
fn lock<T>(mutex: &Mutex<T>) -> MutexGuard<'_, T> {
    mutex.lock().unwrap_or_else(PoisonError::into_inner)
}

#[derive(Clone, Copy, Hash, PartialEq, Eq)]
struct CellRef {
    sheet_idx: usize,
    row: u32,
    col: u32,
}

struct EvalState {
    // None records a scalar operation that the evaluator cannot perform.
    // A spreadsheet error and an empty cell are both ordinary Some values.
    cache: HashMap<CellRef, Option<CellValue>>,
}

/// Where one cell stands in one evaluation pass.
///
/// `Done` values live in the evaluator's cache and are shared by every pass;
/// `InProgress` cells live in the pass's [`EvalSession`].
///
/// ```text
/// NotStarted --read-----------------------------------> InProgress
/// InProgress --value computed, no cycle through it----> Done(value)
/// InProgress --value computed, inside a cycle---------> InProgress (waits for the cycle)
/// InProgress --the cycle's first cell is computed-----> Done(circular error), whole cycle
/// InProgress --unsupported scalar, no cycle or wait---> Done(None)
/// InProgress --other failure, or the pass waits-------> NotStarted
///              on a transport response
/// ```
///
/// Reading an `InProgress` cell yields the circular-reference error and
/// records that the reader is on a cycle with it. Cells that can all reach
/// one another are finished together, when the first of them that was
/// started is computed, and every one of them is `Done` with the
/// circular-reference error, as in LibreOffice (`Err:522`); a cell that only
/// depends on the cycle is computed from that error. No value computed from
/// the placeholder is kept for a cell on the cycle, so results do not depend
/// on which cell is evaluated first.
///
/// A cell whose only cycle is a read of itself keeps the value its formula
/// computes from the error. Several functions read every cell of a range
/// they only measure (`COLUMNS(A1:C1)` in `B1`), and their result does not
/// depend on evaluation order.
enum CellStatus {
    NotStarted,
    /// `index` is the cell's position in [`Traversal::open`].
    InProgress {
        index: usize,
    },
    Done(Option<CellValue>),
}

/// A cell that is [`CellStatus::InProgress`].
struct OpenCell {
    key: CellRef,
    /// The lowest position in [`Traversal::open`] this cell is known to
    /// reach; below its own position, the cell is on a cycle with that one.
    lowest: usize,
}

/// The cells in progress in one pass.
#[derive(Default)]
struct Traversal {
    /// In the order they were started. A cell stays until its cycle closes.
    open: Vec<OpenCell>,
    /// The position in `open` of each cell in it.
    index: HashMap<CellRef, usize>,
    /// Positions in `open` of the cells whose formula is running, outermost
    /// first.
    chain: Vec<usize>,
    /// A result selected using a circular placeholder can depend on the
    /// entry point of the traversal.
    saw_cycle: bool,
}

impl Traversal {
    /// The running formula read the cell at `index`.
    fn reach(&mut self, index: usize) {
        if let Some(reader) = self.chain.last().and_then(|at| self.open.get_mut(*at)) {
            reader.lowest = reader.lowest.min(index);
        }
    }

    /// Remove the cells from `index` onward.
    fn close(&mut self, index: usize) -> Vec<CellRef> {
        let cells: Vec<CellRef> = self.open.drain(index..).map(|cell| cell.key).collect();
        for key in &cells {
            self.index.remove(key);
        }
        cells
    }
}

/// What computing a cell's value settled.
enum Finished {
    /// The cell is on a cycle that a cell started earlier closes.
    OnOpenCycle,
    /// These cells are done: the cell alone, or the cycle it closes.
    Closed(Vec<CellRef>),
}

// Evaluation recovers poisoned locks, so a shared reference can still see
// partially updated state after a panic. Preserve the !RefUnwindSafe contract.
type UnwindMarker = PhantomData<dyn Send + Sync + Unpin + UnwindSafe>;

#[derive(Default)]
struct EvalSession {
    traversal: Mutex<Traversal>,
    _unwind: UnwindMarker,
    /// URLs this pass needs from the caller's transport, in request order.
    #[cfg(feature = "web_functions")]
    requests: Mutex<Vec<String>>,
}

/// A transport response as the synchronous engine sees it.
#[cfg(feature = "web_functions")]
pub(crate) enum Fetched {
    /// No transport is configured.
    NoTransport,
    /// The response body, or `None` when the request failed.
    Body(Option<Vec<u8>>),
    /// Not fetched yet: recorded for the next pass.
    Pending,
}

/// A `[@…]` structured reference outside a table row.
const ROW_CONTEXT: SheetError = SheetError::refused(
    RefusalKind::UnsupportedOperation,
    "evaluate",
    "a this-row structured reference requires row context",
);

/// A structured reference naming a column the table does not have.
const MISSING_COLUMN: SheetError = SheetError::refused(
    RefusalKind::NotFound,
    "evaluate",
    "the table has no column of that name",
);

/// Explicit table syntax requires a table definition from the caller.
const MISSING_TABLE: SheetError = SheetError::refused(
    RefusalKind::UnsupportedContent,
    "evaluate",
    "a structured reference requires a registered table",
);

// Returning an evaluator diagnostic as a cell error lets aggregates ignore
// it, IFERROR substitute a value or a text function write it into the file.
const UNSUPPORTED_FORMULA: SheetError = SheetError::refused(
    RefusalKind::UnsupportedContent,
    "evaluate",
    "the formula requires an operation the scalar evaluator cannot perform",
);

impl EvalSession {
    /// Record a URL the pass needs.
    #[cfg(feature = "web_functions")]
    fn request(&self, url: &str) {
        let mut requests = lock(&self.requests);
        if !requests.iter().any(|known| known == url) {
            requests.push(url.to_owned());
        }
    }

    /// Whether the pass waits on a transport response, so values it computes
    /// may rest on a placeholder.
    fn is_suspended(&self) -> bool {
        #[cfg(feature = "web_functions")]
        {
            !lock(&self.requests).is_empty()
        }
        #[cfg(not(feature = "web_functions"))]
        {
            false
        }
    }

    /// The number of formula cells on the current evaluation chain.
    fn depth(&self) -> usize {
        lock(&self.traversal).chain.len()
    }

    /// The position of `key` among the cells in progress, if it is one.
    fn position(&self, key: CellRef) -> Option<usize> {
        lock(&self.traversal).index.get(&key).copied()
    }

    /// `NotStarted -> InProgress`: the formula of `key` starts running.
    fn begin(&self, key: CellRef) -> usize {
        let mut traversal = lock(&self.traversal);
        let index = traversal.open.len();
        traversal.open.push(OpenCell { key, lowest: index });
        traversal.index.insert(key, index);
        traversal.chain.push(index);
        index
    }

    /// The running formula read the in-progress cell at `index`.
    fn reach(&self, index: usize) {
        let mut traversal = lock(&self.traversal);
        traversal.saw_cycle = true;
        traversal.reach(index);
    }

    /// The formula of the cell at `index` produced a value.
    fn finish(&self, index: usize) -> Finished {
        let mut traversal = lock(&self.traversal);
        traversal.chain.pop();
        let lowest = traversal.open.get(index).map_or(index, |cell| cell.lowest);
        if lowest < index {
            // The cell that read this one is on the same cycle.
            traversal.reach(lowest);
            Finished::OnOpenCycle
        } else {
            Finished::Closed(traversal.close(index))
        }
    }

    /// Discard the failed cell and any open cycle through it. Return whether
    /// the pass has used a circular placeholder.
    fn abandon(&self, index: usize) -> bool {
        let mut traversal = lock(&self.traversal);
        traversal.chain.pop();
        traversal.close(index);
        traversal.saw_cycle
    }
}

#[cfg(test)]
mod session_tests {
    use super::*;

    #[test]
    fn cycle_tracking_is_local_and_clears_on_drop() {
        let key = CellRef {
            sheet_idx: 0,
            row: 1,
            col: 1,
        };
        let first = EvalSession::default();
        let second = EvalSession::default();

        let visit = first.begin(key);
        assert_eq!(first.position(key), Some(visit));
        assert_eq!(second.position(key), None);
        let independent = second.begin(key);

        assert!(matches!(first.finish(visit), Finished::Closed(cells) if cells == [key]));
        assert_eq!(first.position(key), None);
        assert_eq!(first.depth(), 0);
        assert_eq!(second.position(key), Some(independent));
        second.abandon(independent);
        assert_eq!(second.position(key), None);
        assert_eq!(second.depth(), 0);
    }
}

#[cfg(feature = "web_functions")]
use std::future::Future;
#[cfg(feature = "web_functions")]
use std::pin::Pin;

/// Error returned by a caller-provided [`Fetch`] implementation.
#[cfg(feature = "web_functions")]
pub type FetchError = Box<dyn Error + Send + Sync + 'static>;

/// Result returned by a caller-provided [`Fetch`] implementation.
#[cfg(feature = "web_functions")]
pub type FetchResult = std::result::Result<Vec<u8>, FetchError>;

/// Runtime-neutral future returned by [`Fetch::get`].
#[cfg(feature = "web_functions")]
pub type FetchFuture<'a> = Pin<Box<dyn Future<Output = FetchResult> + Send + 'a>>;

/// Caller-owned transport for formula functions that retrieve external data.
///
/// Litchi does not select an async runtime, perform implicit network I/O, or
/// define network policy. Implementations may use any runtime and should stop
/// reading once `max` bytes have been received. The evaluator independently
/// checks that limit before accepting the response.
#[cfg(feature = "web_functions")]
pub trait Fetch: Send + Sync {
    /// Retrieve `url`, returning at most `max` response bytes.
    fn get<'a>(&'a self, url: &'a str, max: usize) -> FetchFuture<'a>;
}

/// Evaluation context used by the engine runtime.
pub(crate) trait EngineCtx: Send + Sync {
    fn get_cell_value(&self, sheet_name: &str, row: u32, col: u32) -> Result<CellValue>;

    fn requires_scalar(&self) -> bool {
        false
    }

    fn in_array_formula(&self) -> bool {
        false
    }

    /// Returns the current evaluation position (sheet, row, col) if a formula is being
    /// evaluated. This is primarily used by functions such as ROW() or COLUMN() that need
    /// to know the location of the formula cell when no explicit reference is supplied.
    fn current_position(&self) -> Option<(String, u32, u32)>;

    /// The number of formula cells on the current evaluation chain.
    fn chain_length(&self) -> usize {
        1
    }

    /// Returns the raw value stored in the workbook without triggering evaluation.
    ///
    /// This is useful for functions like ISFORMULA that need to inspect the cell's
    /// original content rather than the evaluated result.
    fn raw_cell_value(&self, sheet_name: &str, row: u32, col: u32) -> Result<CellValue>;

    /// Returns true if the workbook backing this context uses the 1904 date system.
    fn is_1904_date_system(&self) -> bool;

    fn current_country_code(&self) -> Option<u16> {
        None
    }

    /// The response the caller's transport gave for `url`.
    ///
    /// The engine is synchronous: a URL not fetched yet is recorded and
    /// reported as [`Fetched::Pending`], and the async wrapper fetches it
    /// through the transport and evaluates again.
    #[cfg(feature = "web_functions")]
    fn fetched(&self, url: &str) -> Fetched;

    /// Returns the index of the given sheet (0-based).
    fn get_sheet_index(&self, name: &str) -> Option<usize>;

    /// Returns the total number of sheets in the workbook.
    fn get_sheet_count(&self) -> usize;
}

/// Simple formula evaluator operating on a `WorkbookTrait`.
///
/// The initial implementation is intentionally basic:
/// - For non-formula cells, it returns the stored value.
/// - For formula cells, it returns the cached result if present.
/// - If no cached result is available, it returns an Error cell.
pub struct FormulaEvaluator<'a, W: WorkbookTrait + ?Sized> {
    workbook: &'a W,
    sheet_index: HashMap<String, usize>,
    eval_state: RwLock<EvalState>,
    _unwind: UnwindMarker,
    names: HashMap<String, String>,
    local_names: HashMap<(String, String), String>,
    tables: HashMap<String, NamedTable>,
    max_depth: usize,
    require_scalar: bool,
    array_filter: Option<fn(&parser::Expr) -> bool>,
    #[cfg(feature = "web_functions")]
    fetch: Option<&'a dyn Fetch>,
    /// Transport responses by URL (`None`: the request failed or exceeded
    /// the response bound).
    #[cfg(feature = "web_functions")]
    responses: Mutex<HashMap<String, Option<Vec<u8>>>>,
}

/// Per-evaluation position, borrowed instead of stored in shared mutable state.
struct At<'e, 'w, W: WorkbookTrait + ?Sized> {
    evaluator: &'e FormulaEvaluator<'w, W>,
    session: &'e EvalSession,
    sheet_name: &'e str,
    position: CellRef,
    is_array: bool,
}

#[derive(Clone)]
struct NamedTable {
    sheet: String,
    start_row: u32,
    start_col: u32,
    end_row: u32,
    end_col: u32,
    headers: HashMap<String, u32>,
}

impl<'e, 'w, W: WorkbookTrait + Sync + Send + ?Sized> EngineCtx for At<'e, 'w, W>
where
    SheetError: From<W::Error>,
{
    fn get_cell_value(&self, sheet_name: &str, row: u32, col: u32) -> Result<CellValue> {
        // A range on the formula's own sheet can reuse its resolved index
        // for every cell, including cells whose results are already cached.
        if sheet_name == self.sheet_name {
            return self.evaluator.value_at(
                self.session,
                sheet_name,
                CellRef {
                    row,
                    col,
                    ..self.position
                },
            );
        }
        self.evaluator
            .get_cell_value_in(self.session, sheet_name, row, col)
    }

    fn current_position(&self) -> Option<(String, u32, u32)> {
        Some((
            self.sheet_name.to_owned(),
            self.position.row,
            self.position.col,
        ))
    }

    fn requires_scalar(&self) -> bool {
        self.is_array || self.evaluator.require_scalar
    }

    fn in_array_formula(&self) -> bool {
        self.is_array
    }

    fn chain_length(&self) -> usize {
        self.session.depth()
    }

    fn raw_cell_value(&self, sheet_name: &str, row: u32, col: u32) -> Result<CellValue> {
        // Inspect the record even if its result belongs to an array that
        // cannot be interpreted as a scalar during recalculation.
        let sheet = self.evaluator.workbook.worksheet_by_name(sheet_name)?;
        Ok(sheet.cell(row, col)?.value().clone())
    }

    fn current_country_code(&self) -> Option<u16> {
        self.evaluator.workbook.current_country_code()
    }

    fn is_1904_date_system(&self) -> bool {
        self.evaluator.workbook.is_1904_date_system()
    }

    #[cfg(feature = "web_functions")]
    fn fetched(&self, url: &str) -> Fetched {
        if self.evaluator.fetch.is_none() {
            return Fetched::NoTransport;
        }
        if let Some(response) = lock(&self.evaluator.responses).get(url) {
            return Fetched::Body(response.clone());
        }
        self.session.request(url);
        Fetched::Pending
    }

    fn get_sheet_index(&self, name: &str) -> Option<usize> {
        self.evaluator.sheet_index.get(name).copied()
    }

    fn get_sheet_count(&self) -> usize {
        self.evaluator.workbook.worksheet_names().len()
    }
}

impl<W: WorkbookTrait + Sync + Send + ?Sized> ReferenceResolver for At<'_, '_, W>
where
    SheetError: From<W::Error>,
{
    fn resolve_name(&self, current_sheet: &str, name: &str) -> Result<Option<ResolvedName>> {
        let resolved = self.evaluator.resolve_name(current_sheet, name)?;
        if self.requires_scalar() && resolved.is_none() {
            return Err(UNSUPPORTED_FORMULA);
        }
        Ok(resolved)
    }
}

impl<'a, W: WorkbookTrait + Sync + Send + ?Sized> ReferenceResolver for FormulaEvaluator<'a, W>
where
    SheetError: From<W::Error>,
{
    fn resolve_name(&self, current_sheet: &str, name: &str) -> Result<Option<ResolvedName>> {
        let trimmed = name.trim();
        if trimmed.is_empty() {
            return Ok(None);
        }

        if let Some(resolved) = self.resolve_table_reference(current_sheet, trimmed)? {
            return Ok(Some(resolved));
        }

        let norm = trimmed.to_uppercase();
        if let Some(reference) = self
            .local_names
            .get(&(current_sheet.to_string(), norm.clone()))
        {
            return Ok(self.resolve_reference_string(current_sheet, reference));
        }

        if let Some(reference) = self.names.get(&norm) {
            return Ok(self.resolve_reference_string(current_sheet, reference));
        }

        Ok(None)
    }
}

pub struct TableConfig<'a> {
    pub name: &'a str,
    pub sheet_name: &'a str,
    pub start_row: u32,
    pub start_col: u32,
    pub end_row: u32,
    pub end_col: u32,
    pub headers: &'a [String],
}

impl<'a, W: WorkbookTrait + Sync + Send + ?Sized> FormulaEvaluator<'a, W>
where
    SheetError: From<W::Error>,
{
    /// Create a new evaluator for the given workbook.
    pub fn new(workbook: &'a W) -> Self {
        let mut sheet_index = HashMap::new();
        for (idx, name) in workbook.worksheet_names().iter().enumerate() {
            sheet_index.insert(name.clone(), idx);
        }
        Self {
            workbook,
            sheet_index,
            eval_state: RwLock::new(EvalState {
                cache: HashMap::new(),
            }),
            _unwind: PhantomData,
            names: HashMap::new(),
            local_names: HashMap::new(),
            tables: HashMap::new(),
            max_depth: usize::MAX,
            require_scalar: false,
            array_filter: None,
            #[cfg(feature = "web_functions")]
            fetch: None,
            #[cfg(feature = "web_functions")]
            responses: Mutex::new(HashMap::new()),
        }
    }

    /// Bound the chain of formula cells one evaluation follows; a longer
    /// chain fails with [`litchi_core::sheet::Error::Limit`] of kind
    /// [`LimitKind::Depth`]. Unbounded by default.
    ///
    /// The stack available to formulas nested too deeply for the calling
    /// thread grows with this bound, up to 1 GiB (128 MiB on 32-bit
    /// platforms). Formulas that need more fail with the same error.
    #[must_use]
    pub fn with_max_depth(mut self, depth: usize) -> Self {
        self.max_depth = depth;
        self
    }

    fn clear_results(&mut self) {
        self.eval_state
            .get_mut()
            .unwrap_or_else(PoisonError::into_inner)
            .cache
            .clear();
    }

    /// Refuse unresolved names, unparsed expressions, unknown functions and
    /// array operations that cannot be represented by a single value. These
    /// refusals propagate through dependent formulas, including IFERROR.
    /// Ordinary spreadsheet errors such as division by zero remain values.
    /// Previously computed results are discarded.
    #[must_use]
    pub fn with_scalar_results(mut self) -> Self {
        self.clear_results();
        self.require_scalar = true;
        self
    }

    /// Restrict which parsed array formulas may be computed, including
    /// dependencies of other formulas. A rejected expression returns an
    /// unsupported-content error. Stored values and raw formula inspection
    /// remain available. Changing the filter clears computed results.
    ///
    /// A writer can use this to accept a smaller set of calculations when
    /// updating persistent caches than when displaying a preview.
    #[must_use]
    pub fn with_array_formula_filter(mut self, accept: fn(&parser::Expr) -> bool) -> Self {
        self.clear_results();
        self.array_filter = Some(accept);
        self
    }

    /// Attach the transport used by functions such as `WEBSERVICE`.
    ///
    /// Evaluation is network-inert until a transport is explicitly supplied.
    #[cfg(feature = "web_functions")]
    #[must_use]
    pub fn with_fetch(mut self, fetch: &'a dyn Fetch) -> Self {
        self.clear_results();
        self.responses
            .get_mut()
            .unwrap_or_else(PoisonError::into_inner)
            .clear();
        self.fetch = Some(fetch);
        self
    }

    /// The stored value of a cell, without evaluation.
    fn stored(&self, sheet_name: &str, row: u32, col: u32) -> Result<CellValue> {
        let sheet = self.workbook.worksheet_by_name(sheet_name)?;
        let value: Cow<'_, CellValue> = sheet.cell_value(row, col)?;
        Ok(value.into_owned())
    }

    fn get_cell_value_in(
        &self,
        session: &EvalSession,
        sheet_name: &str,
        row: u32,
        col: u32,
    ) -> Result<CellValue> {
        let Some(sheet_idx) = self.sheet_index.get(sheet_name).copied() else {
            return Err(SheetError::refused(
                RefusalKind::NotFound,
                "evaluate",
                "the formula names a worksheet the workbook does not list",
            ));
        };
        let key = CellRef {
            sheet_idx,
            row,
            col,
        };
        self.value_at(session, sheet_name, key)
    }

    fn value_at(&self, session: &EvalSession, sheet_name: &str, key: CellRef) -> Result<CellValue> {
        let circular = || CellValue::Error("Circular reference detected".to_string());
        let index = match self.status(session, key) {
            CellStatus::Done(value) => return value.ok_or(UNSUPPORTED_FORMULA),
            CellStatus::InProgress { index } => {
                self.check_depth(session)?;
                session.reach(index);
                return Ok(circular());
            },
            CellStatus::NotStarted => {
                self.check_depth(session)?;
                session.begin(key)
            },
        };

        let result = self
            .stored(sheet_name, key.row, key.col)
            .and_then(|stored| match stored {
                // Prefer the cached result embedded in the file.
                CellValue::Formula {
                    cached_value: Some(cached),
                    ..
                } => Ok(*cached),
                // No cached value: evaluate the formula text. Any parsing or
                // semantic issue is reported as `CellValue::Error` rather
                // than a hard failure.
                CellValue::Formula {
                    formula, is_array, ..
                } => self.evaluate_formula(session, sheet_name, key, &formula, is_array),
                other => Ok(other),
            });
        let value = match result {
            Ok(value) => value,
            Err(error) => {
                let saw_cycle = session.abandon(index);
                // A dependent formula must propagate this refusal. Repeating
                // the same unresolved dependency chain for every caller can
                // otherwise exhaust the workbook read budget. Depth, read
                // errors and computations using placeholders stay retryable.
                if self.require_scalar
                    && error == UNSUPPORTED_FORMULA
                    && !saw_cycle
                    && !session.is_suspended()
                {
                    self.eval_state
                        .write()
                        .unwrap_or_else(PoisonError::into_inner)
                        .cache
                        .insert(key, None);
                }
                return Err(error);
            },
        };

        match session.finish(index) {
            Finished::OnOpenCycle => Ok(circular()),
            Finished::Closed(cells) => {
                let value = if cells.len() > 1 { circular() } else { value };
                // A value computed while an external fetch is outstanding may
                // rest on a placeholder; the next pass computes it again.
                if !session.is_suspended() {
                    let mut state = self
                        .eval_state
                        .write()
                        .unwrap_or_else(PoisonError::into_inner);
                    for cell in cells {
                        state.cache.insert(cell, Some(value.clone()));
                    }
                }
                Ok(value)
            },
        }
    }

    fn status(&self, session: &EvalSession, key: CellRef) -> CellStatus {
        if let Some(value) = self
            .eval_state
            .read()
            .unwrap_or_else(PoisonError::into_inner)
            .cache
            .get(&key)
        {
            return CellStatus::Done(value.clone());
        }
        match session.position(key) {
            Some(index) => CellStatus::InProgress { index },
            None => CellStatus::NotStarted,
        }
    }

    /// Refuse to follow a chain of formula cells longer than `max_depth`.
    fn check_depth(&self, session: &EvalSession) -> Result<()> {
        let depth = session.depth();
        if depth >= self.max_depth {
            return Err(SheetError::Limit {
                kind: LimitKind::Depth,
                observed: depth + 1,
                maximum: self.max_depth,
            });
        }
        Ok(())
    }

    pub fn define_name(&mut self, name: &str, reference: &str) {
        self.clear_results();
        self.names
            .insert(name.trim().to_uppercase(), reference.trim().to_string());
    }

    pub fn define_name_local(&mut self, sheet_name: &str, name: &str, reference: &str) {
        self.clear_results();
        self.local_names.insert(
            (sheet_name.to_string(), name.trim().to_uppercase()),
            reference.trim().to_string(),
        );
    }

    pub fn define_table(&mut self, config: TableConfig<'_>) {
        self.clear_results();
        let mut header_map = HashMap::new();
        for (i, h) in config.headers.iter().enumerate() {
            let col = config.start_col + i as u32;
            if col > config.end_col {
                break;
            }
            let key = h.trim().to_uppercase();
            if !key.is_empty() {
                header_map.insert(key, col);
            }
        }
        self.tables.insert(
            config.name.trim().to_uppercase(),
            NamedTable {
                sheet: config.sheet_name.to_string(),
                start_row: config.start_row,
                start_col: config.start_col,
                end_row: config.end_row,
                end_col: config.end_col,
                headers: header_map,
            },
        );
    }

    fn resolve_reference_string(
        &self,
        current_sheet: &str,
        reference: &str,
    ) -> Option<ResolvedName> {
        if let Some(range) = parse_range_reference(current_sheet, reference) {
            return Some(ResolvedName::Range(range));
        }
        if let Some((sheet, row, col)) = parse_single_cell_reference(current_sheet, reference) {
            return Some(ResolvedName::Cell { sheet, row, col });
        }
        None
    }

    fn resolve_table_reference(
        &self,
        _current_sheet: &str,
        name: &str,
    ) -> Result<Option<ResolvedName>> {
        use self::parser::StructuredReference;

        let structured_ref = match parser::parse_structured_reference(name) {
            Some(r) => r,
            None => return Ok(None),
        };

        let table_name = match &structured_ref {
            StructuredReference::WholeTable { table_name }
            | StructuredReference::DataOnly { table_name }
            | StructuredReference::Headers { table_name }
            | StructuredReference::Totals { table_name }
            | StructuredReference::All { table_name }
            | StructuredReference::ThisRow { table_name }
            | StructuredReference::Column { table_name, .. }
            | StructuredReference::ColumnThisRow { table_name, .. }
            | StructuredReference::ColumnRange { table_name, .. }
            | StructuredReference::HeaderColumn { table_name, .. }
            | StructuredReference::TotalsColumn { table_name, .. } => table_name,
        };

        let table = match self.tables.get(&table_name.to_uppercase()) {
            Some(t) => t,
            // Returning None here turns the structured reference into an
            // unresolved scalar name. Aggregates can then discard that error
            // as nonnumeric input and manufacture a result such as SUM=0.
            // Bare identifiers must still fall through to defined-name lookup.
            None if name.contains('[') => {
                return Err(MISSING_TABLE);
            },
            None => return Ok(None),
        };

        let range = match structured_ref {
            StructuredReference::WholeTable { .. } | StructuredReference::All { .. } => RangeRef {
                sheet: table.sheet.clone(),
                start_row: table.start_row,
                start_col: table.start_col,
                end_row: table.end_row,
                end_col: table.end_col,
            },
            StructuredReference::DataOnly { .. } => {
                let mut range = RangeRef {
                    sheet: table.sheet.clone(),
                    start_row: table.start_row,
                    start_col: table.start_col,
                    end_row: table.end_row,
                    end_col: table.end_col,
                };
                if range.start_row < range.end_row {
                    range.start_row += 1;
                }
                range
            },
            StructuredReference::Headers { .. } => RangeRef {
                sheet: table.sheet.clone(),
                start_row: table.start_row,
                start_col: table.start_col,
                end_row: table.start_row,
                end_col: table.end_col,
            },
            StructuredReference::Totals { .. } => RangeRef {
                sheet: table.sheet.clone(),
                start_row: table.end_row,
                start_col: table.start_col,
                end_row: table.end_row,
                end_col: table.end_col,
            },
            StructuredReference::ThisRow { .. } => {
                return Err(ROW_CONTEXT);
            },
            StructuredReference::Column { column_name, .. } => {
                let col = table
                    .headers
                    .get(&column_name.to_uppercase())
                    .copied()
                    .ok_or(MISSING_COLUMN)?;
                let mut range = RangeRef {
                    sheet: table.sheet.clone(),
                    start_row: table.start_row,
                    start_col: col,
                    end_row: table.end_row,
                    end_col: col,
                };
                if range.start_row < range.end_row {
                    range.start_row += 1;
                }
                range
            },
            StructuredReference::ColumnThisRow { column_name, .. } => {
                let _col = table
                    .headers
                    .get(&column_name.to_uppercase())
                    .copied()
                    .ok_or(MISSING_COLUMN)?;
                return Err(ROW_CONTEXT);
            },
            StructuredReference::ColumnRange {
                start_column,
                end_column,
                ..
            } => {
                let start_col = table
                    .headers
                    .get(&start_column.to_uppercase())
                    .copied()
                    .ok_or(MISSING_COLUMN)?;
                let end_col = table
                    .headers
                    .get(&end_column.to_uppercase())
                    .copied()
                    .ok_or(MISSING_COLUMN)?;
                let mut range = RangeRef {
                    sheet: table.sheet.clone(),
                    start_row: table.start_row,
                    start_col,
                    end_row: table.end_row,
                    end_col,
                };
                if range.start_row < range.end_row {
                    range.start_row += 1;
                }
                range
            },
            StructuredReference::HeaderColumn { column_name, .. } => {
                let col = table
                    .headers
                    .get(&column_name.to_uppercase())
                    .copied()
                    .ok_or(MISSING_COLUMN)?;
                RangeRef {
                    sheet: table.sheet.clone(),
                    start_row: table.start_row,
                    start_col: col,
                    end_row: table.start_row,
                    end_col: col,
                }
            },
            StructuredReference::TotalsColumn { column_name, .. } => {
                let col = table
                    .headers
                    .get(&column_name.to_uppercase())
                    .copied()
                    .ok_or(MISSING_COLUMN)?;
                RangeRef {
                    sheet: table.sheet.clone(),
                    start_row: table.end_row,
                    start_col: col,
                    end_row: table.end_row,
                    end_col: col,
                }
            },
        };

        Ok(Some(ResolvedName::Range(range)))
    }

    /// Evaluate a single cell in the given worksheet.
    ///
    /// Row and column are 1-based, consistent with the `Worksheet` trait.
    ///
    /// Evaluation is synchronous. The function is `async` only for
    /// `WEBSERVICE`: a pass that needs a response the caller's `Fetch`
    /// transport has not given yet records the URL, the transport is awaited
    /// for it, and the cell is evaluated again (values already computed stay
    /// cached). Without the `web_functions` feature, or without a transport,
    /// the future completes on its first poll.
    ///
    /// A formula stored as an array can still use ordinary scalar arithmetic.
    /// If it needs an unsupported array operation, evaluation returns an
    /// unsupported-content error. This also stops dependent calculations.
    pub async fn evaluate_cell(&self, sheet_name: &str, row: u32, col: u32) -> Result<CellValue> {
        loop {
            let (session, result) =
                self.pass(|session| self.get_cell_value_in(session, sheet_name, row, col));
            if !self.resume(session).await {
                return result;
            }
        }
    }

    /// Run `work`, which evaluates many cells with this evaluator, and run it
    /// a second time on one thread with a larger stack when a formula needs
    /// more than its share of the calling thread's stack. That formula fails
    /// with a [`LimitKind::Depth`] error whose maximum is below the chain
    /// limit. `work` should stop there and go on from the same cell when it
    /// runs again; values computed so far stay cached.
    #[doc(hidden)]
    pub fn with_stack(&self, work: &(dyn Fn() + Sync)) {
        engine::depth::run(self.max_depth, work);
    }

    /// Run one pass over a new session, with the stack it needs.
    fn pass<T: Send>(
        &self,
        evaluate: impl Fn(&EvalSession) -> Result<T> + Sync,
    ) -> (EvalSession, Result<T>) {
        let once = || {
            let session = EvalSession::default();
            let result = evaluate(&session);
            (session, result)
        };
        // The enclosing evaluation repeats this pass when it has to.
        if engine::depth::is_running() {
            return once();
        }
        let last = Mutex::new(None);
        engine::depth::run(self.max_depth, &|| *lock(&last) = Some(once()));
        last.into_inner()
            .unwrap_or_else(PoisonError::into_inner)
            .expect("a pass stores its result")
    }

    /// Evaluate all cells in a worksheet and return a dense 2D grid
    /// covering the sheet's declared dimensions.
    pub async fn evaluate_sheet(&self, sheet_name: &str) -> Result<Vec<Vec<CellValue>>> {
        loop {
            let (session, result) =
                self.pass(|session| self.evaluate_sheet_in(session, sheet_name));
            if !self.resume(session).await {
                return result;
            }
        }
    }

    fn evaluate_sheet_in(
        &self,
        session: &EvalSession,
        sheet_name: &str,
    ) -> Result<Vec<Vec<CellValue>>> {
        let sheet = self.workbook.worksheet_by_name(sheet_name)?;
        let dims = match sheet.dimensions() {
            Some(d) => d,
            None => return Ok(Vec::new()),
        };

        let (min_row, min_col, max_row, max_col) = dims;
        let mut rows = Vec::new();

        for row in min_row..=max_row {
            let mut out_row = Vec::new();
            for col in min_col..=max_col {
                out_row.push(self.get_cell_value_in(session, sheet_name, row, col)?);
            }
            rows.push(out_row);
        }

        Ok(rows)
    }

    /// Fetch the responses the finished pass of `session` asked for. Returns
    /// whether it fetched any, so the pass must run again.
    #[cfg(feature = "web_functions")]
    async fn resume(&self, session: EvalSession) -> bool {
        let requests = session
            .requests
            .into_inner()
            .unwrap_or_else(PoisonError::into_inner);
        let Some(fetch) = self.fetch.filter(|_| !requests.is_empty()) else {
            return false;
        };
        for url in requests {
            let response = fetch
                .get(&url, engine::MAX_RESPONSE_BYTES)
                .await
                .ok()
                .filter(|bytes| bytes.len() <= engine::MAX_RESPONSE_BYTES);
            lock(&self.responses).insert(url, response);
        }
        true
    }

    #[cfg(not(feature = "web_functions"))]
    async fn resume(&self, _session: EvalSession) -> bool {
        false
    }

    fn evaluate_formula(
        &self,
        session: &EvalSession,
        sheet_name: &str,
        position: CellRef,
        expr: &str,
        is_array: bool,
    ) -> Result<CellValue> {
        let s = expr.trim();
        let body = s.strip_prefix('=').unwrap_or(s);
        if body.is_empty() {
            // A binary workbook can carry a cached formula result whose
            // tokens have no text representation. Dependents cannot use
            // that missing expression as a spreadsheet error value.
            if is_array || self.require_scalar {
                return Err(UNSUPPORTED_FORMULA);
            }
            return Ok(CellValue::Error("Empty formula".to_string()));
        }

        // General expression (e.g., A1+2, 1+2*3, CONCAT("a","b"),
        // TEXTJOIN("-",TRUE,A1:A3)). This uses the small expression parser
        // and runtime engine. If parsing fails, fall back to returning an
        // Error cell rather than panicking.
        if let Some(expr) = parser::expr::parse_tree(sheet_name, body) {
            if is_array && self.array_filter.is_some_and(|accept| !accept(&expr)) {
                return Err(UNSUPPORTED_FORMULA);
            }
            let at = At {
                evaluator: self,
                session,
                sheet_name,
                position,
                is_array,
            };
            // A formula that points to an empty cell yields numeric zero.
            // Convert the result before memoizing it, so a dependent formula
            // sees the same value as a direct read of this cell.
            return engine::evaluate_expression(&at, sheet_name, &expr).map(|value| match value {
                CellValue::Empty => CellValue::Int(0),
                other => other,
            });
        }

        if is_array || self.require_scalar {
            return Err(UNSUPPORTED_FORMULA);
        }

        // Unsupported or unrecognized formula in this MVP implementation.
        Ok(CellValue::Error(format!(
            "Unsupported formula for MVP evaluator: {}",
            s
        )))
    }
}

#[cfg(test)]
mod evaluator_tests {
    use super::*;
    use litchi_core::sheet::{Cell, Worksheet};
    use std::panic::RefUnwindSafe;

    #[derive(Debug)]
    pub(super) struct Book {
        pub(super) names: Vec<String>,
        pub(super) cells: HashMap<(u32, u32), CellValue>,
    }

    pub(super) struct Fixed<'a>(u32, u32, &'a CellValue);

    impl Cell for Fixed<'_> {
        fn column(&self) -> u32 {
            self.1
        }
        fn coordinate(&self) -> String {
            String::new()
        }
        fn row(&self) -> u32 {
            self.0
        }
        fn value(&self) -> &CellValue {
            self.2
        }
    }

    impl Worksheet for Book {
        type Error = SheetError;
        type Cell<'a> = Fixed<'a>;
        type Cells<'a> = std::iter::Empty<Result<Fixed<'a>>>;
        type Rows<'a> = std::iter::Empty<Result<Cow<'a, [CellValue]>>>;

        fn cell(&self, row: u32, column: u32) -> Result<Fixed<'_>> {
            Ok(Fixed(
                row,
                column,
                self.cells.get(&(row, column)).unwrap_or(CellValue::EMPTY),
            ))
        }
        fn cell_by_coordinate(&self, _: &str) -> Result<Fixed<'_>> {
            unreachable!()
        }
        fn cell_value(&self, row: u32, column: u32) -> Result<Cow<'_, CellValue>> {
            Ok(Cow::Borrowed(
                self.cells.get(&(row, column)).unwrap_or(CellValue::EMPTY),
            ))
        }
        fn cells(&self) -> Self::Cells<'_> {
            std::iter::empty()
        }
        fn column_count(&self) -> usize {
            3
        }
        fn dimensions(&self) -> Option<(u32, u32, u32, u32)> {
            Some((1, 1, 1, 3))
        }
        fn name(&self) -> &str {
            &self.names[0]
        }
        fn row(&self, _: usize) -> Result<Cow<'_, [CellValue]>> {
            unreachable!()
        }
        fn row_count(&self) -> usize {
            1
        }
        fn rows(&self) -> Self::Rows<'_> {
            std::iter::empty()
        }
    }

    impl WorkbookTrait for Book {
        type Error = SheetError;
        type Worksheet<'a> = &'a Book;
        type Worksheets<'a> = std::iter::Once<Result<&'a Book>>;

        fn active_sheet_index(&self) -> usize {
            0
        }
        fn active_worksheet(&self) -> Result<&Book> {
            Ok(self)
        }
        fn worksheet_by_index(&self, _: usize) -> Result<&Book> {
            Ok(self)
        }
        fn worksheet_by_name(&self, _: &str) -> Result<&Book> {
            Ok(self)
        }
        fn worksheet_count(&self) -> usize {
            1
        }
        fn worksheet_names(&self) -> &[String] {
            &self.names
        }
        fn worksheets(&self) -> Self::Worksheets<'_> {
            std::iter::once(Ok(self))
        }
    }

    #[tokio::test]
    async fn array_evaluation_refuses_partial_results_but_allows_formula_inspection() {
        let formula = |text: &str, is_array| CellValue::Formula {
            formula: text.to_owned(),
            cached_value: None,
            is_array,
            array_range: None,
        };
        for expression in [
            "SUM(A2:A3+B2:B3)",
            "SUM({1,2,3})",
            "SUM(SEQUENCE(3))",
            "SUM(ISNUMBER(A2:A3))",
            "CONCATENATE(A2:A3)",
            "SUM(VSTACK(2,4))",
            "IFERROR(UNSUPPORTEDMAP(B2),0)",
            "B2#",
        ] {
            let book = Book {
                names: vec!["Sheet1".into()],
                cells: HashMap::from([
                    ((1, 1), formula(expression, true)),
                    ((1, 2), formula("A1*2", false)),
                    ((1, 3), formula("ISFORMULA(A1)", false)),
                    ((1, 4), formula("FORMULATEXT(A1)", false)),
                ]),
            };
            let evaluator = FormulaEvaluator::new(&book);
            for column in [1, 2] {
                assert_eq!(
                    evaluator.evaluate_cell("Sheet1", 1, column).await,
                    Err(UNSUPPORTED_FORMULA),
                    "{expression}"
                );
            }
            assert_eq!(
                evaluator.evaluate_cell("Sheet1", 1, 3).await,
                Ok(CellValue::Bool(true))
            );
            assert_eq!(
                evaluator.evaluate_cell("Sheet1", 1, 4).await,
                Ok(CellValue::String(format!("={expression}")))
            );
        }
    }

    #[tokio::test]
    async fn referenced_blanks_are_zero_only_when_returned_by_a_formula() {
        let formula = |text: &str| CellValue::Formula {
            formula: text.to_owned(),
            cached_value: None,
            is_array: false,
            array_range: None,
        };
        let book = Book {
            names: vec!["Sheet1".into()],
            cells: HashMap::from([
                ((1, 2), formula("A1")),
                ((1, 3), formula("COUNT(A1:B1)")),
                ((1, 4), formula("ISBLANK(A1)")),
                ((1, 5), formula("ISBLANK(B1)")),
                ((1, 6), formula("\"\"")),
                ((1, 7), formula("ISBLANK(F1)")),
                ((1, 8), formula("COUNTBLANK(F1)")),
            ]),
        };
        let evaluator = FormulaEvaluator::new(&book);
        for (column, expected) in [
            (3, CellValue::Int(1)),
            (2, CellValue::Int(0)),
            (4, CellValue::Bool(true)),
            (5, CellValue::Bool(false)),
            (7, CellValue::Bool(false)),
            (8, CellValue::Int(1)),
        ] {
            assert_eq!(
                evaluator.evaluate_cell("Sheet1", 1, column).await,
                Ok(expected),
                "column {column}"
            );
        }
    }

    #[tokio::test]
    async fn named_lookup_arrays_distinguish_missing_names_from_error_cells() {
        let formula = |text: &str| CellValue::Formula {
            formula: text.to_owned(),
            cached_value: None,
            is_array: false,
            array_range: None,
        };
        let book = Book {
            names: vec!["Sheet1".into()],
            cells: HashMap::from([
                ((1, 1), CellValue::Error("#NAME?".into())),
                ((2, 1), CellValue::Int(1)),
                ((1, 2), formula("MATCH(1,Keys,0)")),
                ((2, 2), formula("MATCH(1,ErrorCell,0)")),
                ((3, 2), formula("MATCH(1,MissingKeys,0)")),
            ]),
        };
        let mut evaluator = FormulaEvaluator::new(&book);
        evaluator.define_name("Keys", "Sheet1!A1:A2");
        evaluator.define_name("ErrorCell", "Sheet1!A1");
        for (row, expected) in [
            (1, CellValue::Int(2)),
            (2, CellValue::Error("#N/A".into())),
            (3, CellValue::Error("#NAME?".into())),
        ] {
            assert_eq!(
                evaluator.evaluate_cell("Sheet1", row, 2).await,
                Ok(expected)
            );
        }
        let strict = evaluator.with_scalar_results();
        assert_eq!(
            strict.evaluate_cell("Sheet1", 3, 2).await,
            Err(UNSUPPORTED_FORMULA)
        );
    }

    #[tokio::test]
    async fn scalar_results_keep_evaluation_failures_distinct_from_cell_errors() {
        let formula = |text: &str| CellValue::Formula {
            formula: text.to_owned(),
            cached_value: None,
            is_array: false,
            array_range: None,
        };
        let book = Book {
            names: vec!["Sheet1".into()],
            cells: HashMap::from([
                ((1, 1), formula("IFERROR(UNREGISTERED(A2),0)")),
                ((1, 2), formula("TRIM(A1)")),
                ((1, 3), formula("IFERROR(1/0,TRUE)")),
                ((1, 4), formula("ROWS(Global1)")),
                ((1, 5), formula("IFERROR(A1:A2+1,2)")),
                ((1, 6), formula("IFERROR(A7,2)")),
                ((7, 1), formula("1^2")),
                ((1, 7), formula("IFERROR(A8,1)")),
                ((8, 1), formula("")),
                ((1, 8), formula("COUNT(A8:A9)")),
                ((1, 9), formula("=")),
            ]),
        };
        let evaluator = FormulaEvaluator::new(&book);
        assert!(evaluator.evaluate_cell("Sheet1", 1, 1).await.is_ok());
        let strict = evaluator.with_scalar_results();
        for column in [1, 2, 4, 5, 6, 7, 8, 9] {
            assert_eq!(
                strict.evaluate_cell("Sheet1", 1, column).await,
                Err(UNSUPPORTED_FORMULA),
                "column {column}"
            );
        }
        assert_eq!(
            strict.evaluate_cell("Sheet1", 1, 3).await,
            Ok(CellValue::Bool(true))
        );
    }

    #[tokio::test]
    async fn scalar_refusals_are_shared_until_the_named_inputs_change() {
        let formula = |text: &str| CellValue::Formula {
            formula: text.to_owned(),
            cached_value: None,
            is_array: false,
            array_range: None,
        };
        let book = Book {
            names: vec!["Sheet1".into()],
            cells: HashMap::from([
                ((1, 1), formula("Price*2")),
                ((1, 2), formula("IFERROR(A1,0)")),
                ((2, 1), CellValue::Int(7)),
                ((2, 2), CellValue::Int(9)),
            ]),
        };
        let strict = FormulaEvaluator::new(&book)
            .with_scalar_results()
            .with_max_depth(1);
        // The second read has room for the caller but no further recursion.
        for column in [1, 2] {
            assert_eq!(
                strict.evaluate_cell("Sheet1", 1, column).await,
                Err(UNSUPPORTED_FORMULA)
            );
        }
        let mut strict = strict.with_max_depth(4);
        strict.define_name("Price", "Sheet1!A2");
        assert_eq!(
            strict.evaluate_cell("Sheet1", 1, 2).await,
            Ok(CellValue::Float(14.0))
        );
        strict.define_name_local("Sheet1", "Price", "Sheet1!B2");
        assert_eq!(
            strict.evaluate_cell("Sheet1", 1, 2).await,
            Ok(CellValue::Float(18.0))
        );
    }

    #[tokio::test]
    async fn changing_the_array_filter_discards_previously_computed_dependents() {
        let formula = |text: &str, is_array| CellValue::Formula {
            formula: text.to_owned(),
            cached_value: None,
            is_array,
            array_range: None,
        };
        let book = Book {
            names: vec!["Sheet1".into()],
            cells: HashMap::from([
                ((1, 1), formula("2*3", true)),
                ((1, 2), formula("A1+1", false)),
                ((1, 3), formula("ISFORMULA(A1)", false)),
            ]),
        };
        let evaluator = FormulaEvaluator::new(&book);
        assert_eq!(
            evaluator.evaluate_cell("Sheet1", 1, 2).await,
            Ok(CellValue::Float(7.0))
        );
        let guarded = evaluator.with_array_formula_filter(|_| false);
        assert_eq!(
            guarded.evaluate_cell("Sheet1", 1, 2).await,
            Err(UNSUPPORTED_FORMULA)
        );
        assert_eq!(
            guarded.evaluate_cell("Sheet1", 1, 3).await,
            Ok(CellValue::Bool(true))
        );
    }

    #[test]
    fn evaluator_auto_traits() {
        type Evaluator = FormulaEvaluator<'static, Book>;

        fn assert_shared<T: Send + Sync + Unpin>() {}
        fn assert_ref_unwind_safe<T: RefUnwindSafe>() {}
        fn assert_unwind_safe<T: UnwindSafe>() {}

        // Inference is ambiguous if T is UnwindSafe. For a shared reference,
        // this tests whether its referent implements RefUnwindSafe.
        trait AmbiguousIfUnwindSafe<Marker> {
            fn check() {}
        }
        impl<T> AmbiguousIfUnwindSafe<()> for T {}
        impl<T: UnwindSafe> AmbiguousIfUnwindSafe<u8> for T {}

        assert_ref_unwind_safe::<Book>();
        assert_shared::<Evaluator>();
        assert_shared::<EvalSession>();
        assert_unwind_safe::<EvalSession>();
        <&Evaluator as AmbiguousIfUnwindSafe<_>>::check();
        <&EvalSession as AmbiguousIfUnwindSafe<_>>::check();

        #[cfg(not(feature = "web_functions"))]
        assert_unwind_safe::<Evaluator>();
        #[cfg(feature = "web_functions")]
        <Evaluator as AmbiguousIfUnwindSafe<_>>::check();
    }
}

#[cfg(all(test, feature = "web_functions"))]
mod transport_tests {
    //! `WEBSERVICE` through the evaluator: the synchronous core asks for a
    //! URL, the async entry point awaits the caller's transport, and the
    //! cell is evaluated again.

    use super::evaluator_tests::Book;
    use super::*;
    use std::sync::atomic::{AtomicUsize, Ordering};

    pub(super) fn formula(text: &str) -> CellValue {
        CellValue::Formula {
            formula: text.to_owned(),
            cached_value: None,
            is_array: false,
            array_range: None,
        }
    }

    #[tokio::test]
    async fn missing_table_references_refuse_without_breaking_registered_tables_or_names() {
        for reference in ["Inventory[Quantity]", "Inventory[#All]", "Inventory[]"] {
            let book = Book {
                names: vec!["Sheet1".into()],
                cells: HashMap::from([((1, 3), formula(&format!("SUM({reference})")))]),
            };
            assert_eq!(
                FormulaEvaluator::new(&book)
                    .evaluate_cell("Sheet1", 1, 3)
                    .await,
                Err(MISSING_TABLE)
            );
        }
        let book = Book {
            names: vec!["Sheet1".into()],
            cells: HashMap::from([
                ((1, 3), formula("SUM(Inventory[Quantity])")),
                ((2, 3), formula("SUM(Total)")),
                ((2, 1), CellValue::String("Quantity".into())),
                ((3, 1), CellValue::Int(5)),
                ((4, 1), CellValue::Int(7)),
            ]),
        };
        let mut evaluator = FormulaEvaluator::new(&book);
        assert_eq!(
            evaluator.evaluate_cell("Sheet1", 1, 3).await,
            Err(MISSING_TABLE)
        );
        evaluator.define_table(TableConfig {
            name: "Inventory",
            sheet_name: "Sheet1",
            start_row: 2,
            start_col: 1,
            end_row: 4,
            end_col: 1,
            headers: &["Quantity".into()],
        });
        evaluator.define_name("Total", "Sheet1!A3:A4");
        for row in [1, 2] {
            assert_eq!(
                evaluator.evaluate_cell("Sheet1", row, 3).await.unwrap(),
                CellValue::Float(12.0)
            );
        }
    }

    /// Answers `https://a/` with `https://b/`, `https://b/` with `done`, and
    /// suspends once before each answer, as a real transport would.
    #[derive(Default)]
    struct Chained {
        calls: AtomicUsize,
    }

    impl Fetch for Chained {
        fn get<'a>(&'a self, url: &'a str, _max: usize) -> FetchFuture<'a> {
            self.calls.fetch_add(1, Ordering::Relaxed);
            Box::pin(async move {
                tokio::task::yield_now().await;
                match url {
                    "https://a/" => Ok(b"https://b/".to_vec()),
                    "https://b/" => Ok(b"done".to_vec()),
                    _ => Err("unknown".into()),
                }
            })
        }
    }

    #[tokio::test]
    async fn pending_fetch_does_not_cache_an_unsupported_fallback() {
        let book = Book {
            names: vec!["Sheet1".to_owned()],
            cells: HashMap::from([(
                (1, 1),
                formula(r#"IFERROR(WEBSERVICE("https://b/"),Missing)"#),
            )]),
        };
        let transport = Chained::default();
        let offline = FormulaEvaluator::new(&book).with_scalar_results();
        assert_eq!(
            offline.evaluate_cell("Sheet1", 1, 1).await,
            Err(UNSUPPORTED_FORMULA)
        );
        let online = offline.with_fetch(&transport);
        assert_eq!(
            online.evaluate_cell("Sheet1", 1, 1).await,
            Ok(CellValue::String("done".into()))
        );
        assert_eq!(transport.calls.load(Ordering::Relaxed), 1);
    }

    #[tokio::test]
    async fn webservice_fetches_through_the_transport_and_reevaluates() {
        let book = Book {
            names: vec!["Sheet1".to_owned()],
            cells: HashMap::from([
                ((1, 1), formula("WEBSERVICE(\"https://a/\")")),
                ((1, 2), formula("WEBSERVICE(A1)")),
                ((1, 3), formula("CONCAT(B1,\"!\",A1)")),
            ]),
        };
        let transport = Chained::default();
        let evaluator = FormulaEvaluator::new(&book).with_fetch(&transport);
        assert_eq!(
            evaluator.evaluate_cell("Sheet1", 1, 3).await.unwrap(),
            CellValue::String("done!https://b/".to_owned())
        );
        // One request per distinct URL; the chained one in a second pass.
        assert_eq!(transport.calls.load(Ordering::Relaxed), 2);
        assert_eq!(
            evaluator.evaluate_sheet("Sheet1").await.unwrap(),
            vec![vec![
                CellValue::String("https://b/".to_owned()),
                CellValue::String("done".to_owned()),
                CellValue::String("done!https://b/".to_owned()),
            ]]
        );
        assert_eq!(transport.calls.load(Ordering::Relaxed), 2);
    }

    #[tokio::test]
    async fn webservice_failures_and_missing_transport_keep_their_values() {
        let book = Book {
            names: vec!["Sheet1".to_owned()],
            cells: HashMap::from([((1, 1), formula("WEBSERVICE(\"https://x/\")"))]),
        };
        let transport = Chained::default();
        let evaluator = FormulaEvaluator::new(&book).with_fetch(&transport);
        assert_eq!(
            evaluator.evaluate_cell("Sheet1", 1, 1).await.unwrap(),
            CellValue::Error("#VALUE!".to_owned())
        );
        let offline = FormulaEvaluator::new(&book);
        assert_eq!(
            offline.evaluate_cell("Sheet1", 1, 1).await.unwrap(),
            CellValue::Error("#CONNECT!".to_owned())
        );
    }
}

#[cfg(all(test, feature = "web_functions"))]
mod cycle_tests {
    //! Reference cycles: the result of a cell must not depend on which cell
    //! of the workbook was evaluated first.

    use super::evaluator_tests::Book;
    use super::transport_tests::formula;
    use super::*;

    const CIRCULAR: &str = "Circular reference detected";

    fn book(cells: &[((u32, u32), CellValue)]) -> Book {
        Book {
            names: vec!["Sheet1".to_owned()],
            cells: cells.iter().cloned().collect(),
        }
    }

    /// Every ordering of `0..count`.
    fn orders(count: usize) -> Vec<Vec<usize>> {
        if count == 0 {
            return vec![Vec::new()];
        }
        let mut all = Vec::new();
        for shorter in orders(count - 1) {
            for at in 0..=shorter.len() {
                let mut order = shorter.clone();
                order.insert(at, count - 1);
                all.push(order);
            }
        }
        all
    }

    /// Evaluate row 1 of `book` on a fresh evaluator, one cell at a time in
    /// each possible order, and require the same row every time.
    async fn row_in_every_order(book: &Book, columns: usize) -> Vec<CellValue> {
        let mut expected: Option<Vec<CellValue>> = None;
        for order in orders(columns) {
            let evaluator = FormulaEvaluator::new(book);
            let mut row = vec![CellValue::Empty; columns];
            for &index in &order {
                row[index] = evaluator
                    .evaluate_cell("Sheet1", 1, index as u32 + 1)
                    .await
                    .unwrap();
            }
            match &expected {
                Some(first) => assert_eq!(&row, first, "evaluation order {order:?}"),
                None => expected = Some(row),
            }
        }
        expected.unwrap()
    }

    #[tokio::test]
    async fn an_unsupported_branch_selected_by_a_cycle_remains_retryable() {
        let book = book(&[((1, 1), formula("IFERROR(A1,Missing)"))]);
        let strict = FormulaEvaluator::new(&book).with_scalar_results();
        assert_eq!(
            strict.evaluate_cell("Sheet1", 1, 1).await,
            Err(UNSUPPORTED_FORMULA)
        );
        let key = CellRef {
            sheet_idx: 0,
            row: 1,
            col: 1,
        };
        assert!(matches!(
            strict.status(&EvalSession::default(), key),
            CellStatus::NotStarted
        ));
    }

    #[tokio::test]
    async fn two_cell_cycle_does_not_depend_on_evaluation_order() {
        let book = book(&[
            ((1, 1), formula("IFERROR(B1,0)")),
            ((1, 2), formula("A1+1")),
            ((1, 3), formula("IFERROR(A1,7)")),
        ]);
        let row = row_in_every_order(&book, 3).await;
        assert_eq!(
            row,
            vec![
                CellValue::Error(CIRCULAR.to_owned()),
                CellValue::Error(CIRCULAR.to_owned()),
                CellValue::Int(7),
            ]
        );
        // One pass over the sheet agrees with cell-by-cell evaluation.
        assert_eq!(
            FormulaEvaluator::new(&book)
                .evaluate_sheet("Sheet1")
                .await
                .unwrap(),
            vec![row]
        );
    }

    #[tokio::test]
    async fn cycle_reached_through_a_finished_cell_does_not_depend_on_order() {
        // A1 -> B1 -> D1 -> A1 and A1 -> C1 -> D1: C1 reaches the cycle
        // through D1, which may already be finished when C1 reads it.
        let book = book(&[
            ((1, 1), formula("IFERROR(B1,0)+IFERROR(C1,0)")),
            ((1, 2), formula("D1")),
            ((1, 3), formula("IFERROR(D1,5)")),
            ((1, 4), formula("A1")),
            ((1, 5), formula("IFERROR(C1,9)+F1")),
            ((1, 6), CellValue::Int(3)),
        ]);
        let circular = || CellValue::Error(CIRCULAR.to_owned());
        assert_eq!(
            row_in_every_order(&book, 6).await,
            vec![
                circular(),
                circular(),
                circular(),
                circular(),
                CellValue::Float(12.0),
                CellValue::Int(3),
            ]
        );
    }

    #[tokio::test]
    async fn a_cell_that_reads_only_itself_keeps_its_computed_value() {
        // COLUMNS reads the cells of its range but uses only the shape, so
        // B1 is not an error although its range contains B1.
        let book = book(&[
            ((1, 1), formula("A1+1")),
            ((1, 2), formula("COLUMNS(A1:C1)")),
            ((1, 3), formula("IFERROR(C1,4)")),
        ]);
        assert_eq!(
            row_in_every_order(&book, 3).await,
            vec![
                CellValue::Error(CIRCULAR.to_owned()),
                CellValue::Int(3),
                CellValue::Int(4),
            ]
        );
    }
}
