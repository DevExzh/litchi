//! `File.refresh`: the options from keyword arguments, the refresh with the
//! GIL released, and the summary as a `RefreshSummary`.

use litchi::refresh::{Clock, Options, Summary};
use litchi::transaction::SemanticLimits;
use pyo3::prelude::*;
use pyo3::sync::PyOnceLock;
use pyo3::types::PyType;

use crate::enums::PageNumbers;
use crate::errors::Failure;
use crate::results::RefreshSummary;
use crate::write::Commit;

/// The `clock` argument: text as given, or a `datetime.date` (a
/// `datetime.datetime` is one) whose wall time is formatted to the second.
pub(crate) enum ClockArg {
    Text(String),
    Date(Py<PyAny>),
}

impl<'a, 'py> FromPyObject<'a, 'py> for ClockArg {
    type Error = PyErr;

    fn extract(object: Borrowed<'a, 'py, PyAny>) -> PyResult<Self> {
        static DATE: PyOnceLock<Py<PyType>> = PyOnceLock::new();
        if let Ok(text) = object.extract::<String>() {
            return Ok(Self::Text(text));
        }
        let date = DATE.import(object.py(), "datetime", "date")?;
        if object.is_instance(date)? {
            return Ok(Self::Date(object.to_owned().unbind()));
        }
        Err(Failure::argument("clock must be a str, a datetime.datetime or a datetime.date").into())
    }
}

impl ClockArg {
    /// The clock text `Clock::parse` reads.
    pub(crate) fn text(self, py: Python<'_>) -> PyResult<String> {
        static DATETIME: PyOnceLock<Py<PyType>> = PyOnceLock::new();
        let date = match self {
            Self::Text(text) => return Ok(text),
            Self::Date(date) => date,
        };
        let date = date.bind(py);
        let pattern = if date.is_instance(DATETIME.import(py, "datetime", "datetime")?)? {
            "%Y-%m-%dT%H:%M:%S"
        } else {
            "%Y-%m-%d"
        };
        date.call_method1("strftime", (pattern,))
            .and_then(|text| text.extract())
            .map_err(|_| {
                Failure::argument("clock must be a str, a datetime.datetime or a datetime.date")
                    .into()
            })
    }
}

/// The options and limits from the keyword arguments.
pub(crate) fn options(
    clock: Option<&str>,
    write_cache: bool,
    page_numbers: PageNumbers,
    mark_dirty: bool,
    max_changes: Option<usize>,
    max_bytes: Option<usize>,
) -> Result<(Options, SemanticLimits), Failure> {
    let read = |error: litchi::Error| Failure::read(&error);
    let policy = page_numbers.to_core();
    let mut options = Options::new()
        .write_cache(write_cache)
        .mark_dirty(mark_dirty)
        .page_numbers(policy);
    if let Some(clock) = clock {
        options = options.clock(Clock::parse(clock).map_err(read)?);
    }
    let mut limits = SemanticLimits::builder();
    if let Some(count) = max_changes {
        limits = limits.max_expanded_targets(count).map_err(read)?;
    }
    if let Some(bytes) = max_bytes {
        limits = limits.max_staged_bytes(bytes).map_err(read)?;
    }
    Ok((options, limits.build().map_err(read)?))
}

/// The Commit of a refresh: `value` is the summary dict.
pub(crate) fn commit(
    py: Python<'_>,
    commit: litchi::transaction::Commit<Summary>,
) -> PyResult<Commit> {
    let diagnostics = *commit.diagnostics();
    let (file, patch, summary) = commit.into_parts();
    let value = Bound::new(py, RefreshSummary::of(&summary)?)?;
    Commit::new(
        py,
        file,
        Some(crate::write::Patch::one(patch)),
        diagnostics.changed(),
        diagnostics.operations(),
        None,
        Some(value.into_any().unbind()),
    )
}
