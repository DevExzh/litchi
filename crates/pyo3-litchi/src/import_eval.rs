//! `File.import_csv`, `File.evaluate` and `File.recalculate`: the Rust work
//! runs with the GIL released; the results are built as result classes.

use litchi::calc::Options as CalcOptions;
use litchi::import::Options;
use litchi::transaction::SemanticLimits;
use pyo3::prelude::*;
use pyo3::pybacked::{PyBackedBytes, PyBackedStr};

use crate::enums::CsvEncoding;
use crate::errors::Failure;
use crate::results::ImportSummary;
use crate::write::Commit;

/// The source text: `bytes` as given, `str` as UTF-8.
#[derive(FromPyObject)]
pub(crate) enum Source {
    Bytes(PyBackedBytes),
    Text(PyBackedStr),
}

impl Source {
    pub(crate) fn bytes(&self) -> &[u8] {
        match self {
            Self::Bytes(bytes) => bytes,
            Self::Text(text) => text.as_bytes(),
        }
    }
}

fn one_char(name: &str, value: &str) -> Result<char, Failure> {
    let value = match value {
        "\\t" | "tab" => "\t",
        other => other,
    };
    let mut characters = value.chars();
    match (characters.next(), characters.next()) {
        (Some(character), None) => Ok(character),
        _ => Err(Failure::argument(format!("{name} must be one character"))),
    }
}

/// The import options and limits from the keyword arguments.
pub(crate) fn options(
    delimiter: Option<&str>,
    quote: Option<&str>,
    header: bool,
    encoding: CsvEncoding,
    infer: bool,
    formulas: bool,
    max_cells: Option<usize>,
    max_bytes: Option<usize>,
) -> Result<(Options, SemanticLimits), Failure> {
    let mut options = Options::csv()
        .header(header)
        .infer(infer)
        .formulas(formulas)
        .quote(quote.map(|quote| one_char("quote", quote)).transpose()?);
    if let Some(delimiter) = delimiter {
        options = options.delimiter(one_char("delimiter", delimiter)?);
    }
    options = options.encoding(encoding.to_core());
    let read = |error: litchi::Error| Failure::read(&error);
    let mut limits = SemanticLimits::builder();
    if let Some(cells) = max_cells {
        limits = limits.max_expanded_targets(cells).map_err(read)?;
    }
    if let Some(bytes) = max_bytes {
        limits = limits.max_staged_bytes(bytes).map_err(read)?;
    }
    Ok((options, limits.build().map_err(read)?))
}

/// The Commit of an import: `value` is the `ImportSummary`.
pub(crate) fn import_commit(
    py: Python<'_>,
    commit: litchi::transaction::Commit<litchi::import::Summary>,
) -> PyResult<Commit> {
    let diagnostics = *commit.diagnostics();
    let (file, patch, summary) = commit.into_parts();
    let value = Bound::new(py, ImportSummary::of(&summary))?;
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

/// The evaluation options.
pub(crate) fn calc_options(recalculate: bool) -> CalcOptions {
    CalcOptions::new().recalculate(recalculate)
}
