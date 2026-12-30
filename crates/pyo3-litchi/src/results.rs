//! The small fixed records the verbs return: frozen classes with typed
//! attributes, built from the Rust results once the GIL is held again.

use litchi::calc::Value;
use pyo3::prelude::*;
use pyo3::types::PyList;

use crate::enums::{ErrorCode, FormulaStatus, RefreshStatus, ValueOrigin};
use crate::errors::Failure;
use crate::paths::Path;

/// Registers the result classes.
pub fn register(m: &Bound<'_, PyModule>) -> PyResult<()> {
    m.add_class::<ItemResult>()?;
    m.add_class::<ItemWarning>()?;
    m.add_class::<PartInfo>()?;
    m.add_class::<AddedPart>()?;
    m.add_class::<RawSetResult>()?;
    m.add_class::<Evaluated>()?;
    m.add_class::<RecalculatedCell>()?;
    m.add_class::<Recalculation>()?;
    m.add_class::<ImportSummary>()?;
    m.add_class::<MergeSummary>()?;
    m.add_class::<RefreshField>()?;
    m.add_class::<RefreshSummary>()?;
    Ok(())
}

/// A warning attached to a command result.
#[pyclass(frozen, eq, get_all, module = "litchi_py")]
#[derive(Clone, Debug, PartialEq)]
pub struct ItemWarning {
    code: Code,
    message: String,
    property: Option<String>,
    suggestion: Option<String>,
    item: Option<usize>,
}

impl From<&litchi::Error> for ItemWarning {
    fn from(warning: &litchi::Error) -> Self {
        Self {
            code: Code(warning.code()),
            message: warning.message().into(),
            property: warning.property_wire().map(str::to_owned),
            suggestion: warning.suggestion().map(str::to_owned),
            item: warning.item(),
        }
    }
}

#[pymethods]
impl ItemWarning {
    fn __str__(&self) -> &str {
        &self.message
    }
}

/// One batch item's result in ``Commit.results``: OfficeCLI's
/// ``BatchResult`` members, in input order.
///
/// A successful item has ``success`` True and ``changed``; an ``add`` also
/// has the new element's ``path`` and a ``set`` with ``find`` the match
/// count ``matched``. A failed item (best-effort mode) has ``success`` False
/// and the error's ``code``, ``error`` (the message) and ``suggestion``.
#[pyclass(frozen, eq, get_all, module = "litchi_py")]
#[derive(Clone, Debug, PartialEq)]
pub struct ItemResult {
    /// The item's zero-based position in the batch.
    index: usize,
    /// Whether the item applied.
    success: bool,
    /// A successful item: whether it changed the document.
    changed: Option<bool>,
    /// Standalone JSON value of a successful batch read, otherwise None.
    output: Option<Output>,
    /// A successful add: the new element's canonical path.
    path: Option<Path>,
    /// A successful set with ``find``: the number of matches.
    matched: Option<usize>,
    /// Warnings in command order, including skipped properties and stale previews.
    warnings: Vec<ItemWarning>,
    /// A failed item: the error code.
    code: Option<Code>,
    /// A failed item: the error message.
    error: Option<String>,
    /// A failed item: how to recover, or None.
    suggestion: Option<String>,
}

// Decode on access so callers can inspect status without materializing a
// potentially large tree of Python objects for every successful read.
#[derive(Clone, Debug, PartialEq)]
struct Output(Box<str>);

impl<'py> IntoPyObject<'py> for &Output {
    type Target = PyAny;
    type Output = Bound<'py, PyAny>;
    type Error = PyErr;

    fn into_pyobject(self, py: Python<'py>) -> PyResult<Self::Output> {
        py.import("json")?.call_method1("loads", (self.0.as_ref(),))
    }
}

/// An error code attribute: `litchi_py.ErrorCode` in Python.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
struct Code(litchi::Code);

impl<'py> IntoPyObject<'py> for &Code {
    type Target = PyAny;
    type Output = Bound<'py, PyAny>;
    type Error = PyErr;

    fn into_pyobject(self, py: Python<'py>) -> PyResult<Self::Output> {
        ErrorCode(self.0).into_pyobject(py)
    }
}

impl ItemResult {
    /// The result of the item at `index`.
    pub(crate) fn of(index: usize, result: &litchi::ItemResult) -> Result<Self, Failure> {
        let mut out = Self {
            index,
            success: false,
            changed: None,
            output: None,
            path: None,
            matched: None,
            warnings: Vec::new(),
            code: None,
            error: None,
            suggestion: None,
        };
        match result {
            litchi::ItemResult::Applied(applied) => {
                out.success = true;
                out.warnings = applied.warnings.iter().map(ItemWarning::from).collect();
                out.changed = Some(applied.changed);
                out.path = applied
                    .path
                    .as_deref()
                    .map(|path| Path::from_text(&path.to_string()))
                    .transpose()?;
                out.matched = applied.matched();
            },
            litchi::ItemResult::Read(read) => {
                out.success = true;
                out.changed = Some(false);
                out.output = Some(Output(read.json().into()));
                out.warnings = read.warnings.iter().map(ItemWarning::from).collect();
            },
            litchi::ItemResult::Failed(error) => {
                out.warnings = error.warnings().iter().map(ItemWarning::from).collect();
                let failure = Failure::read(error);
                out.code = Some(Code(failure.code()));
                out.error = Some(failure.message().to_owned());
                out.suggestion = failure.suggestion().map(str::to_owned);
            },
            _ => {
                out.code = Some(Code(litchi::Code::InternalError));
                out.error = Some("an unknown item result".to_owned());
            },
        }
        Ok(out)
    }
}

#[pymethods]
impl ItemResult {
    fn __repr__(&self) -> String {
        if self.success {
            format!(
                "ItemResult(index={}, success=True, changed={})",
                self.index,
                py_bool(self.changed.unwrap_or(false))
            )
        } else {
            format!(
                "ItemResult(index={}, success=False, code={})",
                self.index,
                self.code.map_or("None", |code| code.0.as_str())
            )
        }
    }
}

/// The result list of a batch.
pub(crate) fn item_results<'py>(
    py: Python<'py>,
    results: &[litchi::ItemResult],
) -> PyResult<Bound<'py, PyList>> {
    let items = results
        .iter()
        .enumerate()
        .map(|(index, result)| ItemResult::of(index, result))
        .collect::<Result<Vec<_>, _>>()?;
    PyList::new(py, items)
}

/// One package part in ``File.parts()``.
#[pyclass(frozen, eq, get_all, module = "litchi_py")]
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct PartInfo {
    /// The part name, for example "/word/document.xml".
    name: String,
    /// The part's content type; empty when the package declares none.
    content_type: String,
}

impl PartInfo {
    pub(crate) fn of(part: &litchi::raw::PartInfo) -> Self {
        Self {
            name: part.name().to_owned(),
            content_type: part.content_type().to_owned(),
        }
    }
}

#[pymethods]
impl PartInfo {
    fn __repr__(&self) -> String {
        format!(
            "PartInfo(name={:?}, content_type={:?})",
            self.name, self.content_type
        )
    }
}

/// ``File.add_part``'s ``Commit.value``: the new part and the relationship
/// that links it.
#[pyclass(frozen, eq, get_all, module = "litchi_py")]
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct AddedPart {
    /// The new part's name.
    part: String,
    /// The id of the relationship from the parent.
    relationship_id: String,
}

impl AddedPart {
    pub(crate) fn new(part: String, relationship_id: String) -> Self {
        Self {
            part,
            relationship_id,
        }
    }
}

#[pymethods]
impl AddedPart {
    fn __repr__(&self) -> String {
        format!(
            "AddedPart(part={:?}, relationship_id={:?})",
            self.part, self.relationship_id
        )
    }
}

/// ``File.raw_set``'s ``Commit.value``.
#[pyclass(frozen, eq, get_all, module = "litchi_py")]
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct RawSetResult {
    /// How many elements the XPath matched (each was edited).
    matched: usize,
}

impl RawSetResult {
    pub(crate) fn new(matched: usize) -> Self {
        Self { matched }
    }
}

#[pymethods]
impl RawSetResult {
    fn __repr__(&self) -> String {
        format!("RawSetResult(matched={})", self.matched)
    }
}

/// A cell value: None (empty), a bool, a float, or text (an error value is
/// its spelling, "#DIV/0!").
#[derive(Clone, Debug, PartialEq)]
pub(crate) enum CellValue {
    Empty,
    Bool(bool),
    Number(f64),
    Text(String),
}

impl<'py> IntoPyObject<'py> for &CellValue {
    type Target = PyAny;
    type Output = Bound<'py, PyAny>;
    type Error = PyErr;

    fn into_pyobject(self, py: Python<'py>) -> PyResult<Self::Output> {
        Ok(match self {
            CellValue::Empty => py.None().into_bound(py),
            CellValue::Bool(value) => pyo3::types::PyBool::new(py, *value).to_owned().into_any(),
            CellValue::Number(number) => pyo3::types::PyFloat::new(py, *number).into_any(),
            CellValue::Text(text) => pyo3::types::PyString::new(py, text).into_any(),
        })
    }
}

impl CellValue {
    /// The value of a cell, or `Empty` for none (a formula the engine
    /// cannot evaluate). A kind of value these bindings do not know is an
    /// `internal_error`, never a silent `None`.
    pub(crate) fn of(value: Option<&Value>) -> Result<Self, Failure> {
        Ok(match value {
            None | Some(Value::Empty) => Self::Empty,
            Some(Value::Bool(value)) => Self::Bool(*value),
            Some(Value::Number(number)) => Self::Number(*number),
            Some(Value::Text(text)) => Self::Text(text.to_string()),
            Some(Value::Error(error)) => Self::Text(error.as_str().to_owned()),
            Some(_) => {
                return Err(Failure::new(
                    litchi::Code::InternalError,
                    "Litchi reported a kind of cell value these bindings do not know",
                ));
            },
        })
    }

    fn repr(&self) -> String {
        match self {
            Self::Empty => "None".to_owned(),
            Self::Bool(value) => py_bool(*value).to_owned(),
            Self::Number(number) => format!("{number:?}"),
            Self::Text(text) => format!("{text:?}"),
        }
    }
}

/// ``File.evaluate``'s result.
#[pyclass(frozen, eq, get_all, module = "litchi_py")]
#[derive(Clone, Debug, PartialEq)]
pub struct Evaluated {
    /// The value; an error value is its spelling ("#DIV/0!").
    value: CellValue,
    /// Where the value came from.
    origin: ValueOrigin,
}

impl Evaluated {
    pub(crate) fn of(evaluated: &litchi::calc::Evaluated) -> Result<Self, Failure> {
        use litchi::calc::Origin;
        let origin = match evaluated.origin() {
            Origin::Literal => ValueOrigin::Literal,
            Origin::Cached => ValueOrigin::Cached,
            Origin::Computed => ValueOrigin::Computed,
            _ => {
                return Err(Failure::new(
                    litchi::Code::InternalError,
                    "Litchi reported a value origin these bindings do not know",
                ));
            },
        };
        Ok(Self {
            value: CellValue::of(Some(evaluated.value()))?,
            origin,
        })
    }
}

#[pymethods]
impl Evaluated {
    fn __repr__(&self) -> String {
        format!(
            "Evaluated(value={}, origin=ValueOrigin.{:?})",
            self.value.repr(),
            self.origin
        )
    }
}

/// One formula of ``File.recalculate``'s ``cells``.
#[pyclass(frozen, eq, get_all, module = "litchi_py")]
#[derive(Clone, Debug, PartialEq)]
pub struct RecalculatedCell {
    /// The worksheet's zero-based tab position.
    sheet: usize,
    /// The zero-based row.
    row: u32,
    /// The zero-based column.
    column: u32,
    /// The formula as stored, without "=".
    formula: String,
    /// The cached result.
    cached_value: CellValue,
    /// The computed result; None when the engine cannot evaluate it.
    computed_value: CellValue,
    /// How the two compare.
    status: FormulaStatus,
}

#[pymethods]
impl RecalculatedCell {
    fn __repr__(&self) -> String {
        format!(
            "RecalculatedCell(sheet={}, row={}, column={}, formula={:?}, status=FormulaStatus.{:?})",
            self.sheet, self.row, self.column, self.formula, self.status
        )
    }
}

/// ``File.recalculate``'s result: the counts and one record per formula.
#[pyclass(frozen, get_all, module = "litchi_py")]
pub struct Recalculation {
    /// How many formulas were recalculated.
    formulas: usize,
    /// How many computed results equal the cached ones.
    r#match: usize,
    /// How many differ.
    mismatch: usize,
    /// How many had no cached result.
    uncached: usize,
    /// How many the engine cannot evaluate.
    unsupported: usize,
    /// How many are volatile (NOW, TODAY, RAND).
    volatile: usize,
    /// Every formula, in workbook order.
    cells: Py<PyList>,
}

impl Recalculation {
    pub(crate) fn of(py: Python<'_>, report: &litchi::calc::Report) -> PyResult<Self> {
        use litchi::calc::Status;
        let mut cells = Vec::with_capacity(report.formulas().len());
        for formula in report.formulas() {
            let status = match formula.status() {
                Status::Match => FormulaStatus::Match,
                Status::Mismatch => FormulaStatus::Mismatch,
                Status::Uncached => FormulaStatus::Uncached,
                Status::Unsupported => FormulaStatus::Unsupported,
                Status::Volatile => FormulaStatus::Volatile,
                _ => {
                    return Err(Failure::new(
                        litchi::Code::InternalError,
                        "Litchi reported a formula status these bindings do not know",
                    )
                    .into());
                },
            };
            cells.push(RecalculatedCell {
                sheet: formula.sheet(),
                row: formula.row(),
                column: formula.column(),
                formula: formula.text().to_owned(),
                cached_value: CellValue::of(formula.cached())?,
                computed_value: CellValue::of(formula.computed())?,
                status,
            });
        }
        Ok(Self {
            formulas: report.formulas().len(),
            r#match: report.matches(),
            mismatch: report.mismatches(),
            uncached: report.uncached(),
            unsupported: report.unsupported(),
            volatile: report.volatile(),
            cells: PyList::new(py, cells)?.unbind(),
        })
    }
}

#[pymethods]
impl Recalculation {
    fn __repr__(&self) -> String {
        format!(
            "Recalculation(formulas={}, match={}, mismatch={}, uncached={}, unsupported={}, volatile={})",
            self.formulas,
            self.r#match,
            self.mismatch,
            self.uncached,
            self.unsupported,
            self.volatile
        )
    }
}

/// ``File.import_csv``'s ``Commit.value``: content-free facts about the
/// import.
#[pyclass(frozen, eq, get_all, module = "litchi_py")]
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct ImportSummary {
    /// The worksheet's zero-based tab position.
    sheet: usize,
    /// The zero-based origin row.
    row: u32,
    /// The zero-based origin column.
    column: u32,
    /// Records imported, the header included.
    rows: u32,
    /// Fields in the longest record.
    columns: u32,
    /// Non-empty fields written.
    cells: usize,
    /// Fields written as text.
    texts: usize,
    /// Fields written as numbers.
    numbers: usize,
    /// Fields written as booleans.
    booleans: usize,
    /// Fields written as date serials with a date format.
    dates: usize,
    /// Date fields kept as text (before the epoch, or XLS).
    dates_as_text: usize,
    /// Fields written as formulas.
    formulas: usize,
    /// Empty fields (each clears an existing cell's value).
    empty: usize,
}

impl ImportSummary {
    pub(crate) fn of(summary: &litchi::import::Summary) -> Self {
        Self {
            sheet: summary.sheet(),
            row: summary.row(),
            column: summary.column(),
            rows: summary.rows(),
            columns: summary.columns(),
            cells: summary.cells(),
            texts: summary.texts(),
            numbers: summary.numbers(),
            booleans: summary.booleans(),
            dates: summary.dates(),
            dates_as_text: summary.dates_as_text(),
            formulas: summary.formulas(),
            empty: summary.empty(),
        }
    }
}

#[pymethods]
impl ImportSummary {
    fn __repr__(&self) -> String {
        format!(
            "ImportSummary(sheet={}, row={}, column={}, rows={}, columns={}, cells={})",
            self.sheet, self.row, self.column, self.rows, self.columns, self.cells
        )
    }
}

/// ``File.merge``'s ``Commit.value``.
#[pyclass(frozen, eq, get_all, module = "litchi_py")]
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct MergeSummary {
    /// Placeholders replaced.
    replacements: usize,
    /// Word merge fields replaced.
    fields: usize,
    /// Word merge fields left in place (other content inside their markup).
    skipped_fields: usize,
    /// The record keys used, sorted.
    keys: Vec<String>,
    /// The keys the template uses and the record lacks, sorted.
    unresolved: Vec<String>,
}

impl MergeSummary {
    pub(crate) fn of(summary: &litchi::merge::Summary) -> Self {
        Self {
            replacements: summary.replacements(),
            fields: summary.fields(),
            skipped_fields: summary.skipped_fields(),
            keys: summary.keys().iter().map(ToString::to_string).collect(),
            unresolved: summary
                .unresolved()
                .iter()
                .map(ToString::to_string)
                .collect(),
        }
    }
}

#[pymethods]
impl MergeSummary {
    fn __repr__(&self) -> String {
        format!(
            "MergeSummary(replacements={}, fields={}, skipped_fields={}, keys={:?}, unresolved={:?})",
            self.replacements, self.fields, self.skipped_fields, self.keys, self.unresolved
        )
    }
}

/// One entry of ``RefreshSummary.fields``.
#[pyclass(frozen, eq, get_all, module = "litchi_py")]
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct RefreshField {
    /// The field type in upper case: "TOC", "SEQ", "PAGE", "SLIDENUM",
    /// "FORMULA", ...
    r#type: String,
    /// Where the field is ("/body/p[3]", "/slide[2]", "Sheet1!B4"), when it
    /// has an address.
    path: Option<String>,
    /// What the refresh did with it.
    status: RefreshStatus,
    /// Why the field was not refreshed, when there is more to say.
    reason: Option<String>,
}

#[pymethods]
impl RefreshField {
    fn __repr__(&self) -> String {
        format!(
            "RefreshField(type={:?}, path={:?}, status=RefreshStatus.{:?})",
            self.r#type, self.path, self.status
        )
    }
}

/// ``File.refresh``'s ``Commit.value``.
#[pyclass(frozen, eq, get_all, module = "litchi_py")]
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct RefreshSummary {
    /// Fields whose result was written.
    refreshed: usize,
    /// Bookmarks added for table of contents entries.
    bookmarks: usize,
    /// Table of contents entries left without a page number.
    missing_page_numbers: usize,
    /// Every field met, in document order.
    fields: Vec<RefreshField>,
}

impl RefreshSummary {
    pub(crate) fn of(summary: &litchi::refresh::Summary) -> Result<Self, Failure> {
        let fields = summary
            .fields()
            .iter()
            .map(|field| {
                let status = RefreshStatus::ALL
                    .iter()
                    .copied()
                    .find(|status| status.to_core() == field.status())
                    .ok_or_else(|| {
                        Failure::new(
                            litchi::Code::InternalError,
                            "Litchi reported a refresh status these bindings do not know",
                        )
                    })?;
                Ok(RefreshField {
                    r#type: field.kind().to_owned(),
                    path: field.location().map(str::to_owned),
                    status,
                    reason: field.reason().map(str::to_owned),
                })
            })
            .collect::<Result<Vec<_>, _>>()?;
        Ok(Self {
            refreshed: summary.refreshed(),
            bookmarks: summary.bookmarks(),
            missing_page_numbers: summary.missing_page_numbers(),
            fields,
        })
    }
}

#[pymethods]
impl RefreshSummary {
    fn __repr__(&self) -> String {
        format!(
            "RefreshSummary(refreshed={}, bookmarks={}, missing_page_numbers={}, fields=[{} entries])",
            self.refreshed,
            self.bookmarks,
            self.missing_page_numbers,
            self.fields.len()
        )
    }
}

/// Python's spelling of a boolean.
const fn py_bool(value: bool) -> &'static str {
    if value { "True" } else { "False" }
}
