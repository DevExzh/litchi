//! `File.merge`: the data record from a dict or JSON text, the merge with the
//! GIL released, and the summary as a `MergeSummary`.

use litchi::merge::{Options, Record, Summary};
use litchi::transaction::SemanticLimits;
use pyo3::prelude::*;
use pyo3::pybacked::{PyBackedBytes, PyBackedStr};
use pyo3::types::{PyDict, PyMapping};

use crate::enums::MissingPolicy;
use crate::errors::Failure;
use crate::results::MergeSummary;
use crate::write::Commit;

/// The merge record argument: a mapping (written as JSON through the
/// standard `json` module) or JSON text as `str` or `bytes`.
#[derive(FromPyObject)]
pub(crate) enum Data<'py> {
    Bytes(PyBackedBytes),
    Text(PyBackedStr),
    Mapping(Bound<'py, PyMapping>),
}

impl Data<'_> {
    /// The record's JSON text.
    pub(crate) fn json_text(&self) -> PyResult<Vec<u8>> {
        match self {
            Self::Bytes(bytes) => Ok(bytes.to_vec()),
            Self::Text(text) => Ok(text.as_bytes().to_vec()),
            Self::Mapping(mapping) => {
                let py = mapping.py();
                let kwargs = PyDict::new(py);
                kwargs.set_item("ensure_ascii", false)?;
                let text = py
                    .import("json")?
                    .call_method("dumps", (mapping,), Some(&kwargs))
                    .map_err(|_| {
                        Failure::argument(
                            "data must be a mapping of JSON values (None, bool, int, float, str, \
                             lists and mappings), or JSON text",
                        )
                    })?;
                let text: PyBackedStr = text.extract()?;
                Ok(text.as_bytes().to_vec())
            },
        }
    }
}

/// The one record of `source`, under `limits`.
pub(crate) fn record(source: &[u8], limits: &SemanticLimits) -> Result<Record, Failure> {
    let data =
        litchi::merge::Data::from_json(source, limits).map_err(|error| Failure::read(&error))?;
    let mut records = data.into_records();
    if records.len() != 1 {
        return Err(
            Failure::argument("merge data must be one record: a mapping or a JSON object")
                .with_suggestion("call merge once per record"),
        );
    }
    Ok(records.remove(0))
}

/// The options and limits from the keyword arguments.
pub(crate) fn options(
    missing: MissingPolicy,
    fields: bool,
    max_replacements: Option<usize>,
    max_bytes: Option<usize>,
) -> Result<(Options, SemanticLimits), Failure> {
    let missing = missing.to_core();
    let read = |error: litchi::Error| Failure::read(&error);
    let mut limits = SemanticLimits::builder();
    if let Some(count) = max_replacements {
        limits = limits.max_expanded_targets(count).map_err(read)?;
    }
    if let Some(bytes) = max_bytes {
        limits = limits.max_staged_bytes(bytes).map_err(read)?;
    }
    Ok((
        Options::new().missing(missing).fields(fields),
        limits.build().map_err(read)?,
    ))
}

/// The Commit of a merge: `value` is the summary dict.
pub(crate) fn commit(
    py: Python<'_>,
    commit: litchi::transaction::Commit<Summary>,
) -> PyResult<Commit> {
    let diagnostics = *commit.diagnostics();
    let (file, patch, summary) = commit.into_parts();
    let value = Bound::new(py, MergeSummary::of(&summary))?;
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
