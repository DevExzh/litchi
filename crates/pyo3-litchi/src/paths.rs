//! Typed addresses: `Path` (one element) and `Selector` (the elements a
//! query matches), and the argument types that take them or their text.
//!
//! Both classes hold the canonical text of a parsed value, so every value
//! is valid by construction: `parse` checks text with the same grammar the
//! verbs use and raises `PathError` (`invalid_path`, `invalid_selector`)
//! otherwise, and each builder method produces text and parses it. A verb
//! that takes a `Path` or `Selector` passes its canonical text on; a verb
//! that takes text parses it as before.

use std::fmt::Write as _;

use litchi::path::PathArg as CorePathArg;
use litchi::query::QueryArg;
use pyo3::prelude::*;
use pyo3::pybacked::PyBackedStr;
use pyo3::types::PyType;

use crate::enums::Comparison;
use crate::errors::Failure;
use crate::ints;

/// Registers `Path` and `Selector`.
pub fn register(m: &Bound<'_, PyModule>) -> PyResult<()> {
    m.add_class::<Path>()?;
    m.add_class::<Selector>()?;
    Ok(())
}

/// `litchi_py.vocabulary.ElementKind`: an element kind's name.
pub(crate) struct Kind(PyBackedStr);

impl<'a, 'py> FromPyObject<'a, 'py> for Kind {
    type Error = PyErr;

    fn extract(object: Borrowed<'a, 'py, PyAny>) -> PyResult<Self> {
        static CLASS: pyo3::sync::PyOnceLock<Py<PyType>> = pyo3::sync::PyOnceLock::new();
        let class =
            crate::enums::class(object.py(), &CLASS, "litchi_py.vocabulary", "ElementKind")?;
        if !object.is_instance(class)? {
            return Err(Failure::argument("expected a litchi_py.ElementKind member")
                .with_suggestion(
                    "pass a member such as ElementKind.Paragraph, or convert a name with \
                     ElementKind(name)",
                )
                .into());
        }
        Ok(Self(object.getattr("value")?.extract()?))
    }
}

impl Kind {
    pub(crate) fn as_str(&self) -> &str {
        &self.0
    }
}

/// An OfficeCLI path: the address of one element (``/body/p[3]``,
/// ``/Sheet1/B2``, ``/slide[1]/shape[2]``).
///
/// Build one with ``Path.parse`` or from ``Path.root()`` and
/// ``Path.sheet(name)`` with ``child``, ``last``, ``named`` and ``cell``.
/// A Path holds its canonical text (``str(path)``): Excel notation is
/// rewritten (``Path.parse("Sheet1!B2")`` is ``/Sheet1/B2``). Paths compare
/// and hash by that text. Every verb that takes a path takes a Path or path
/// text.
///
/// Example:
///     >>> from litchi_py import ElementKind, Path
///     >>> Path.root().child(ElementKind.Body).child(ElementKind.Paragraph, 3)
///     Path('/body/paragraph[3]')
#[pyclass(frozen, eq, hash, str, from_py_object, module = "litchi_py")]
#[derive(Clone, Debug, PartialEq, Eq, Hash)]
pub struct Path {
    text: String,
}

impl std::fmt::Display for Path {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        f.write_str(&self.text)
    }
}

impl Path {
    /// The Path `text` names, canonical.
    pub(crate) fn from_text(text: &str) -> Result<Self, Failure> {
        let arg = CorePathArg::parse(text).map_err(|error| Failure::read(&error))?;
        Ok(Self {
            text: arg.path().to_string(),
        })
    }

    /// This path with `step` appended.
    fn join(&self, step: &str) -> Result<Self, Failure> {
        let mut text = String::with_capacity(self.text.len() + step.len() + 1);
        text.push_str(self.text.trim_end_matches('/'));
        text.push('/');
        text.push_str(step);
        Self::from_text(&text)
    }

    pub(crate) fn as_str(&self) -> &str {
        &self.text
    }
}

#[pymethods]
impl Path {
    /// Parse path text, as every verb parses it.
    ///
    /// Args:
    ///     text: An OfficeCLI path ("/body/p[3]", "Sheet1!B2", or a relative
    ///         path such as "tr[2]/tc[1]")
    ///
    /// Returns:
    ///     The Path
    ///
    /// Raises:
    ///     PathError: (a LookupError) If the text is not a path
    ///         ("invalid_path")
    #[staticmethod]
    fn parse(text: PyBackedStr) -> PyResult<Self> {
        Ok(Self::from_text(&text)?)
    }

    /// The document root, ``/``.
    #[staticmethod]
    fn root() -> Self {
        Self { text: "/".into() }
    }

    /// A workbook's worksheet by name: ``/name``.
    ///
    /// Raises:
    ///     PathError: (a LookupError) If the name cannot be a path step
    #[staticmethod]
    fn sheet(name: PyBackedStr) -> PyResult<Self> {
        Ok(Self::root().join(&name)?)
    }

    /// The child of kind ``kind`` below this path: the ``ordinal``-th one
    /// (1-based, as the path grammar counts), or the step without an index.
    ///
    /// Raises:
    ///     PathError: (a LookupError) If ``ordinal`` is below 1
    #[pyo3(signature = (kind, ordinal = None))]
    fn child(
        &self,
        kind: Kind,
        #[pyo3(from_py_with = ints::ordinal)] ordinal: Option<u32>,
    ) -> PyResult<Self> {
        let mut step = kind.as_str().to_owned();
        if let Some(ordinal) = ordinal {
            // Writing into a `String` cannot fail.
            let _ = write!(step, "[{ordinal}]");
        }
        Ok(self.join(&step)?)
    }

    /// The last child of kind ``kind`` below this path: ``kind[last()]``.
    fn last(&self, kind: Kind) -> PyResult<Self> {
        Ok(self.join(&format!("{}[last()]", kind.as_str()))?)
    }

    /// A step by name below this path: a worksheet at a workbook's root, a
    /// style id under ``/styles``.
    ///
    /// Raises:
    ///     PathError: (a LookupError) If the name cannot be a path step
    fn named(&self, name: PyBackedStr) -> PyResult<Self> {
        Ok(self.join(&name)?)
    }

    /// A cell or cell range below this worksheet path (``"B2"``,
    /// ``"A1:C5"``).
    ///
    /// Raises:
    ///     PathError: (a LookupError) If the reference is not a cell
    ///         reference
    fn cell(&self, reference: PyBackedStr) -> PyResult<Self> {
        Ok(self.join(&reference)?)
    }

    /// The canonical text.
    #[getter]
    fn text(&self) -> &str {
        &self.text
    }

    fn __repr__(&self, py: Python<'_>) -> PyResult<String> {
        Ok(format!(
            "Path({})",
            pyo3::types::PyString::new(py, &self.text).repr()?
        ))
    }
}

/// An OfficeCLI selector: the elements a query matches
/// (``paragraph[style=Heading1]``, ``Sheet1!row[Amount>5000]``).
///
/// Build one with ``Selector.parse`` or with ``Selector.of(kind)``,
/// ``where`` and ``within``. A Selector holds its canonical text
/// (``str(selector)``) and compares and hashes by it. ``File.query`` takes a
/// Selector or selector text; the write verbs take a Selector scoped to a
/// path (``within``) as their target.
///
/// Example:
///     >>> from litchi_py import Comparison, ElementKind, Selector
///     >>> Selector.of(ElementKind.Paragraph).where("style", Comparison.Eq, "Heading1")
///     Selector('paragraph[style=Heading1]')
#[pyclass(frozen, eq, hash, str, from_py_object, module = "litchi_py")]
#[derive(Clone, Debug, PartialEq, Eq, Hash)]
pub struct Selector {
    text: String,
}

impl std::fmt::Display for Selector {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        f.write_str(&self.text)
    }
}

impl Selector {
    /// The Selector `text` names, canonical.
    fn from_text(text: &str) -> Result<Self, Failure> {
        let arg = QueryArg::parse(text).map_err(|error| Failure::read(&error))?;
        let text = match arg.query() {
            Some(query) => query.to_string(),
            None => text.to_owned(),
        };
        Ok(Self { text })
    }

    pub(crate) fn as_str(&self) -> &str {
        &self.text
    }
}

/// A predicate value: a number or boolean as written, text quoted with the
/// grammar's escapes (`\"` and `\\`).
#[derive(FromPyObject)]
enum PredicateValue {
    Bool(bool),
    Int(i64),
    Float(f64),
    Text(PyBackedStr),
}

impl PredicateValue {
    fn write(&self, out: &mut String) {
        // Writing into a `String` cannot fail.
        let _ = match self {
            Self::Bool(value) => write!(out, "{value}"),
            Self::Int(value) => write!(out, "{value}"),
            Self::Float(value) => write!(out, "{value}"),
            Self::Text(text) => {
                out.push('"');
                for character in text.chars() {
                    if character == '"' || character == '\\' {
                        out.push('\\');
                    }
                    out.push(character);
                }
                out.push('"');
                Ok(())
            },
        };
    }
}

#[pymethods]
impl Selector {
    /// Parse selector text, as ``File.query`` parses it.
    ///
    /// Raises:
    ///     PathError: (a LookupError) If the text is not a selector
    ///         ("invalid_selector")
    #[staticmethod]
    fn parse(text: PyBackedStr) -> PyResult<Self> {
        Ok(Self::from_text(&text)?)
    }

    /// The selector matching every element of kind ``kind``.
    #[staticmethod]
    fn of(kind: Kind) -> PyResult<Self> {
        Ok(Self::from_text(kind.as_str())?)
    }

    /// This selector with one more predicate on its last element:
    /// ``[key op value]``. Text values are quoted, so any text is matched
    /// literally.
    ///
    /// Args:
    ///     key: A predicate key (a property name, or a table's header name
    ///         for rows)
    ///     op: The comparison
    ///     value: The value to compare with
    ///
    /// Raises:
    ///     PathError: (a LookupError) If the key cannot be a predicate key
    ///         ("invalid_selector")
    #[pyo3(name = "where")]
    fn where_(&self, key: PyBackedStr, op: Comparison, value: PredicateValue) -> PyResult<Self> {
        let mut text = String::with_capacity(self.text.len() + key.len() + 8);
        text.push_str(&self.text);
        text.push('[');
        text.push_str(&key);
        text.push_str(op.value());
        value.write(&mut text);
        text.push(']');
        Ok(Self::from_text(&text)?)
    }

    /// This selector scoped to the elements below ``scope``: the form a
    /// write verb's target takes (``/body/paragraph[...]``).
    fn within(&self, scope: &Path) -> PyResult<Self> {
        let mut text = String::with_capacity(scope.text.len() + self.text.len() + 1);
        text.push_str(scope.text.trim_end_matches('/'));
        text.push('/');
        text.push_str(&self.text);
        Ok(Self::from_text(&text)?)
    }

    /// The canonical text.
    #[getter]
    fn text(&self) -> &str {
        &self.text
    }

    fn __repr__(&self, py: Python<'_>) -> PyResult<String> {
        Ok(format!(
            "Selector({})",
            pyo3::types::PyString::new(py, &self.text).repr()?
        ))
    }
}

/// A path argument: a `Path`, or path text the verb parses.
#[derive(FromPyObject)]
pub(crate) enum PathArg {
    Path(Path),
    Text(PyBackedStr),
}

impl PathArg {
    pub(crate) fn as_str(&self) -> &str {
        match self {
            Self::Path(path) => path.as_str(),
            Self::Text(text) => text,
        }
    }

    pub(crate) fn into_string(self) -> String {
        match self {
            Self::Path(path) => path.text,
            Self::Text(text) => text.to_string(),
        }
    }
}

/// A selector argument: a `Selector`, or selector text the verb parses.
#[derive(FromPyObject)]
pub(crate) enum SelectorArg {
    Selector(Selector),
    Text(PyBackedStr),
}

impl SelectorArg {
    pub(crate) fn as_str(&self) -> &str {
        match self {
            Self::Selector(selector) => selector.as_str(),
            Self::Text(text) => text,
        }
    }
}

/// A write verb's target: a `Path`, a `Selector` scoped to a path, or the
/// text of either.
#[derive(FromPyObject)]
pub(crate) enum TargetArg {
    Path(Path),
    Selector(Selector),
    Text(PyBackedStr),
}

impl TargetArg {
    pub(crate) fn as_str(&self) -> &str {
        match self {
            Self::Path(path) => path.as_str(),
            Self::Selector(selector) => selector.as_str(),
            Self::Text(text) => text,
        }
    }

    pub(crate) fn into_string(self) -> String {
        match self {
            Self::Path(path) => path.text,
            Self::Selector(selector) => selector.text,
            Self::Text(text) => text.to_string(),
        }
    }
}
