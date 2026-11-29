//! The closed vocabularies of the API as Rust enums that convert to and from
//! the `enum.Enum` classes of `litchi_py._enums`.
//!
//! Each Python class is the source of the type checker's view; its member
//! values are the wire spellings. [`py_enum!`] declares the Rust side once:
//! the variants with their spellings, a `FromPyObject` that accepts only a
//! member of the Python class (anything else is `invalid_argument`, naming
//! the class), and an `IntoPyObject` that returns the member. The classes
//! are imported from `litchi_py._enums` the first time they are needed and
//! kept for the life of the process.
//!
//! [`vocabularies`] reports every Rust table, keyed by the Python class
//! name, so the Python suite can compare both sides; the error codes and view
//! modes come straight from `litchi::Code::ALL` and `Mode::ALL`, so a code or
//! mode Rust adds fails that comparison until Python learns it.

use pyo3::exceptions::PyRuntimeError;
use pyo3::prelude::*;
use pyo3::sync::PyOnceLock;
use pyo3::types::{PyDict, PyType};

use crate::errors::Failure;

/// The Python class `name` of `litchi_py.<module>`, imported once.
pub(crate) fn class<'py>(
    py: Python<'py>,
    cell: &'static PyOnceLock<Py<PyType>>,
    module: &str,
    name: &str,
) -> PyResult<&'py Bound<'py, PyType>> {
    cell.import(py, module, name)
}

/// The member of the enum class `cls` whose value is `value`.
pub(crate) fn member<'py>(cls: &Bound<'py, PyType>, value: &str) -> PyResult<Bound<'py, PyAny>> {
    cls.call1((value,)).map_err(|_| {
        PyRuntimeError::new_err(format!(
            "litchi_py: {} has no member with the value {value:?}; the bindings and the \
             Python package are out of step",
            cls.name()
                .map_or_else(|_| "an enum".to_owned(), |name| name.to_string())
        ))
    })
}

/// Declares a Rust enum mirroring one `litchi_py._enums` class.
macro_rules! py_enum {
    (
        $(#[$meta:meta])*
        $vis:vis enum $name:ident = $class:literal {
            $($(#[$vmeta:meta])* $variant:ident => $value:literal),+ $(,)?
        }
    ) => {
        $(#[$meta])*
        #[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
        $vis enum $name {
            $($(#[$vmeta])* $variant),+
        }

        impl $name {
            /// Every variant, in the Python class's order.
            pub(crate) const ALL: &'static [Self] = &[$(Self::$variant),+];

            /// The Python member's value.
            pub(crate) const fn value(self) -> &'static str {
                match self {
                    $(Self::$variant => $value),+
                }
            }

            /// The Python class.
            pub(crate) fn class(py: Python<'_>) -> PyResult<&Bound<'_, pyo3::types::PyType>> {
                static CLASS: pyo3::sync::PyOnceLock<Py<pyo3::types::PyType>> =
                    pyo3::sync::PyOnceLock::new();
                $crate::enums::class(py, &CLASS, "litchi_py._enums", $class)
            }
        }

        impl<'a, 'py> FromPyObject<'a, 'py> for $name {
            type Error = PyErr;

            fn extract(object: pyo3::Borrowed<'a, 'py, PyAny>) -> PyResult<Self> {
                let class = Self::class(object.py())?;
                if !object.is_instance(class)? {
                    return Err($crate::errors::Failure::argument(concat!(
                        "expected a litchi_py.", $class, " member"
                    ))
                    .with_suggestion(concat!(
                        "pass a litchi_py.", $class, " member, or convert text with ",
                        $class, ".parse or ", $class, "(value)"
                    ))
                    .into());
                }
                let value: pyo3::pybacked::PyBackedStr = object.getattr("value")?.extract()?;
                Self::ALL
                    .iter()
                    .copied()
                    .find(|variant| variant.value() == &*value)
                    .ok_or_else(|| {
                        PyRuntimeError::new_err(concat!(
                            "litchi_py: a ", $class,
                            " member has no Rust counterpart; the bindings and the Python \
                             package are out of step"
                        ))
                    })
            }
        }

        impl<'py> IntoPyObject<'py> for $name {
            type Target = PyAny;
            type Output = Bound<'py, PyAny>;
            type Error = PyErr;

            fn into_pyobject(self, py: Python<'py>) -> PyResult<Self::Output> {
                $crate::enums::member(Self::class(py)?, self.value())
            }
        }
    };
}

py_enum! {
    /// `litchi_py.OnLoss`: how conversion fidelity findings are handled.
    pub(crate) enum OnLoss = "OnLoss" {
        Degrade => "degrade",
        Fail => "fail",
    }
}

impl OnLoss {
    pub(crate) const fn to_core(self) -> litchi_convert::OnLoss {
        match self {
            Self::Degrade => litchi_convert::OnLoss::Degrade,
            Self::Fail => litchi_convert::OnLoss::Fail,
        }
    }
}

py_enum! {
    /// `litchi_py.FileFormat`.
    pub(crate) enum FileFormat = "FileFormat" {
        Doc => "doc",
        Docx => "docx",
        Ppt => "ppt",
        Pptx => "pptx",
        Xls => "xls",
        Xlsx => "xlsx",
        Xlsb => "xlsb",
        Odt => "odt",
        Ods => "ods",
        Odp => "odp",
        Odg => "odg",
        Odc => "odc",
        Odf => "odf",
        Odi => "odi",
        Odm => "odm",
        Oth => "oth",
        Pages => "pages",
        Keynote => "keynote",
        Numbers => "numbers",
        Rtf => "rtf",
        Odb => "odb",
    }
}

impl FileFormat {
    /// The Python value of a detected format.
    ///
    /// Every format of this Litchi build has a Python value; a format a
    /// newer Litchi adds before these bindings learn it is reported as an
    /// internal error instead of being given another format's name.
    pub(crate) fn from_core(format: litchi::FileFormat) -> Result<Self, Failure> {
        use litchi::FileFormat as Core;
        Ok(match format {
            Core::Doc => Self::Doc,
            Core::Docx => Self::Docx,
            Core::Ppt => Self::Ppt,
            Core::Pptx => Self::Pptx,
            Core::Xls => Self::Xls,
            Core::Xlsx => Self::Xlsx,
            Core::Xlsb => Self::Xlsb,
            Core::Odt => Self::Odt,
            Core::Ods => Self::Ods,
            Core::Odp => Self::Odp,
            Core::Odg => Self::Odg,
            Core::Odc => Self::Odc,
            Core::Odf => Self::Odf,
            Core::Odi => Self::Odi,
            Core::Odm => Self::Odm,
            Core::Oth => Self::Oth,
            Core::Odb => Self::Odb,
            Core::Pages => Self::Pages,
            Core::Keynote => Self::Keynote,
            Core::Numbers => Self::Numbers,
            Core::Rtf => Self::Rtf,
            other => return Err(Failure::unknown_format(other)),
        })
    }

    /// The core format of this value.
    pub(crate) const fn to_core(self) -> litchi::FileFormat {
        use litchi::FileFormat as Core;
        match self {
            Self::Doc => Core::Doc,
            Self::Docx => Core::Docx,
            Self::Ppt => Core::Ppt,
            Self::Pptx => Core::Pptx,
            Self::Xls => Core::Xls,
            Self::Xlsx => Core::Xlsx,
            Self::Xlsb => Core::Xlsb,
            Self::Odt => Core::Odt,
            Self::Ods => Core::Ods,
            Self::Odp => Core::Odp,
            Self::Odg => Core::Odg,
            Self::Odc => Core::Odc,
            Self::Odf => Core::Odf,
            Self::Odi => Core::Odi,
            Self::Odm => Core::Odm,
            Self::Oth => Core::Oth,
            Self::Odb => Core::Odb,
            Self::Pages => Core::Pages,
            Self::Keynote => Core::Keynote,
            Self::Numbers => Core::Numbers,
            Self::Rtf => Core::Rtf,
        }
    }
}

py_enum! {
    /// `litchi_py.ViewMode`.
    pub(crate) enum ViewMode = "ViewMode" {
        Text => "text",
        Annotated => "annotated",
        Outline => "outline",
        Stats => "stats",
        Issues => "issues",
        Forms => "forms",
        Html => "html",
        Svg => "svg",
        Screenshot => "screenshot",
        Pdf => "pdf",
    }
}

impl ViewMode {
    /// The Rust view mode.
    pub(crate) fn to_core(self) -> Result<litchi::view::Mode, Failure> {
        litchi::view::Mode::parse(self.value()).ok_or_else(|| {
            Failure::new(
                litchi::Code::InternalError,
                format!("Litchi has no view mode {:?}", self.value()),
            )
        })
    }
}

py_enum! {
    /// `litchi_py.BatchMode`.
    pub(crate) enum BatchMode = "BatchMode" {
        Atomic => "atomic",
        BestEffort => "best_effort",
    }
}

impl BatchMode {
    /// The Rust batch mode.
    pub(crate) const fn to_core(self) -> litchi::BatchMode {
        match self {
            Self::Atomic => litchi::BatchMode::Atomic,
            Self::BestEffort => litchi::BatchMode::BestEffort,
        }
    }
}

py_enum! {
    /// `litchi_py.Comparison`.
    pub(crate) enum Comparison = "Comparison" {
        Eq => "=",
        Ne => "!=",
        Contains => "~=",
        Gt => ">",
        Lt => "<",
        Ge => ">=",
        Le => "<=",
    }
}

py_enum! {
    /// `litchi_py.CsvEncoding`.
    pub(crate) enum CsvEncoding = "CsvEncoding" {
        Auto => "auto",
        Utf8 => "utf-8",
        Utf16Le => "utf-16le",
        Utf16Be => "utf-16be",
    }
}

impl CsvEncoding {
    /// The Rust encoding.
    pub(crate) const fn to_core(self) -> litchi::import::Encoding {
        use litchi::import::Encoding;
        match self {
            Self::Auto => Encoding::Auto,
            Self::Utf8 => Encoding::Utf8,
            Self::Utf16Le => Encoding::Utf16Le,
            Self::Utf16Be => Encoding::Utf16Be,
        }
    }
}

py_enum! {
    /// `litchi_py.MissingPolicy`.
    pub(crate) enum MissingPolicy = "MissingPolicy" {
        Keep => "keep",
        Empty => "empty",
    }
}

impl MissingPolicy {
    /// The Rust policy.
    pub(crate) const fn to_core(self) -> litchi::merge::Missing {
        match self {
            Self::Keep => litchi::merge::Missing::Keep,
            Self::Empty => litchi::merge::Missing::Empty,
        }
    }
}

py_enum! {
    /// `litchi_py.PageNumbers`.
    pub(crate) enum PageNumbers = "PageNumbers" {
        Keep => "keep",
        Require => "require",
    }
}

impl PageNumbers {
    /// The Rust policy.
    pub(crate) const fn to_core(self) -> litchi::refresh::PageNumbers {
        match self {
            Self::Keep => litchi::refresh::PageNumbers::Keep,
            Self::Require => litchi::refresh::PageNumbers::Require,
        }
    }
}

py_enum! {
    /// `litchi_py.PartType`.
    pub(crate) enum PartType = "PartType" {
        Chart => "chart",
        Header => "header",
        Footer => "footer",
    }
}

py_enum! {
    /// `litchi_py.RawAction`.
    pub(crate) enum RawAction = "RawAction" {
        Append => "append",
        Prepend => "prepend",
        InsertBefore => "insertbefore",
        InsertAfter => "insertafter",
        Replace => "replace",
        Remove => "remove",
        SetAttr => "setattr",
    }
}

impl RawAction {
    /// The Rust action.
    pub(crate) const fn to_core(self) -> litchi::raw::Action {
        use litchi::raw::Action;
        match self {
            Self::Append => Action::Append,
            Self::Prepend => Action::Prepend,
            Self::InsertBefore => Action::InsertBefore,
            Self::InsertAfter => Action::InsertAfter,
            Self::Replace => Action::Replace,
            Self::Remove => Action::Remove,
            Self::SetAttr => Action::SetAttr,
        }
    }
}

py_enum! {
    /// `litchi_py.ValueOrigin`.
    pub(crate) enum ValueOrigin = "ValueOrigin" {
        Literal => "literal",
        Cached => "cached",
        Computed => "computed",
    }
}

py_enum! {
    /// `litchi_py.FormulaStatus`.
    pub(crate) enum FormulaStatus = "FormulaStatus" {
        Match => "match",
        Mismatch => "mismatch",
        Uncached => "uncached",
        Unsupported => "unsupported",
        Volatile => "volatile",
    }
}

impl RefreshStatus {
    /// The core status (exhaustive over the Python members).
    pub(crate) const fn to_core(self) -> litchi::refresh::Status {
        use litchi::refresh::Status;
        match self {
            Self::Refreshed => Status::Refreshed,
            Self::Unchanged => Status::Unchanged,
            Self::Stale => Status::Stale,
            Self::NeedsLayout => Status::NeedsLayout,
            Self::NeedsClock => Status::NeedsClock,
            Self::Locked => Status::Locked,
            Self::Unresolved => Status::Unresolved,
            Self::Unsupported => Status::Unsupported,
        }
    }
}

py_enum! {
    /// `litchi_py.RefreshStatus`.
    pub(crate) enum RefreshStatus = "RefreshStatus" {
        Refreshed => "refreshed",
        Unchanged => "unchanged",
        Stale => "stale",
        NeedsLayout => "needs_layout",
        NeedsClock => "needs_clock",
        Locked => "locked",
        Unresolved => "unresolved",
        Unsupported => "unsupported",
    }
}

/// `litchi_py.ErrorCode`: the Python member of a Rust error code, found by
/// its wire spelling, so the Rust enum is the only table.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) struct ErrorCode(pub(crate) litchi::Code);

impl ErrorCode {
    /// The Python class.
    pub(crate) fn class(py: Python<'_>) -> PyResult<&Bound<'_, PyType>> {
        static CLASS: PyOnceLock<Py<PyType>> = PyOnceLock::new();
        class(py, &CLASS, "litchi_py._enums", "ErrorCode")
    }
}

impl<'py> IntoPyObject<'py> for ErrorCode {
    type Target = PyAny;
    type Output = Bound<'py, PyAny>;
    type Error = PyErr;

    fn into_pyobject(self, py: Python<'py>) -> PyResult<Self::Output> {
        member(Self::class(py)?, self.0.as_str())
    }
}

/// Every Rust vocabulary table, keyed by its Python class name: the values
/// the Rust side converts, in its order. Private API for the vocabulary sync
/// test.
#[pyfunction]
pub(crate) fn _vocabularies(py: Python<'_>) -> PyResult<Bound<'_, PyDict>> {
    fn values(table: impl IntoIterator<Item = &'static str>) -> Vec<&'static str> {
        table.into_iter().collect()
    }
    let tables = PyDict::new(py);
    tables.set_item(
        "ErrorCode",
        values(litchi::Code::ALL.iter().map(|code| code.as_str())),
    )?;
    tables.set_item(
        "ViewMode",
        values(litchi::view::Mode::ALL.iter().map(|mode| mode.name())),
    )?;
    tables.set_item(
        "FileFormat",
        values(FileFormat::ALL.iter().map(|format| format.value())),
    )?;
    tables.set_item(
        "BatchMode",
        values(BatchMode::ALL.iter().map(|v| v.value())),
    )?;
    tables.set_item("OnLoss", values(["degrade", "fail"]))?;
    tables.set_item(
        "Comparison",
        values(Comparison::ALL.iter().map(|v| v.value())),
    )?;
    tables.set_item(
        "CsvEncoding",
        values(CsvEncoding::ALL.iter().map(|v| v.value())),
    )?;
    tables.set_item(
        "MissingPolicy",
        values(MissingPolicy::ALL.iter().map(|v| v.value())),
    )?;
    tables.set_item(
        "PageNumbers",
        values(PageNumbers::ALL.iter().map(|v| v.value())),
    )?;
    tables.set_item("PartType", values(PartType::ALL.iter().map(|v| v.value())))?;
    tables.set_item(
        "RawAction",
        values(
            RawAction::ALL
                .iter()
                .map(|action| action.to_core().as_str()),
        ),
    )?;
    tables.set_item(
        "ValueOrigin",
        values(ValueOrigin::ALL.iter().map(|v| v.value())),
    )?;
    tables.set_item(
        "FormulaStatus",
        values(FormulaStatus::ALL.iter().map(|v| v.value())),
    )?;
    tables.set_item(
        "VerbName",
        values(
            litchi::capabilities::Verb::ALL
                .iter()
                .map(|verb| verb.as_str()),
        ),
    )?;
    tables.set_item(
        "RefreshStatus",
        values(RefreshStatus::ALL.iter().map(|v| v.value())),
    )?;
    Ok(tables)
}

#[cfg(test)]
mod tests {
    use super::*;

    /// Every Rust format has a Python value and back.
    #[test]
    fn file_formats_round_trip() {
        for format in FileFormat::ALL {
            assert_eq!(FileFormat::from_core(format.to_core()).ok(), Some(*format));
        }
    }

    /// Every Python view mode is a Rust view mode.
    #[test]
    fn view_modes_are_rust_modes() {
        for mode in ViewMode::ALL {
            assert_eq!(
                mode.to_core().ok().map(litchi::view::Mode::name),
                Some(mode.value())
            );
        }
        assert_eq!(ViewMode::ALL.len(), litchi::view::Mode::ALL.len());
    }

    /// The Python spellings are Rust's, for every enum whose core type
    /// spells itself (the core enums are `#[non_exhaustive]` and, but for
    /// `Code`, `Mode` and `Verb`, have no `ALL` to compare member lists).
    #[test]
    fn spellings_match_rust() {
        for action in RawAction::ALL {
            assert_eq!(action.value(), action.to_core().as_str());
        }
        for status in RefreshStatus::ALL {
            assert_eq!(status.value(), status.to_core().as_str());
        }
        use litchi::path::CompareOp;
        // Listed by hand until `CompareOp` has an `ALL` constant to derive
        // the operators from.
        let ops = [
            CompareOp::Eq,
            CompareOp::Ne,
            CompareOp::Contains,
            CompareOp::Gt,
            CompareOp::Lt,
            CompareOp::Ge,
            CompareOp::Le,
        ];
        let spelled: Vec<&str> = ops.iter().map(|op| op.as_str()).collect();
        let ours: Vec<&str> = Comparison::ALL.iter().map(|op| op.value()).collect();
        assert_eq!(spelled, ours);
        for encoding in CsvEncoding::ALL {
            assert_eq!(
                litchi::import::Encoding::parse(encoding.value()),
                Some(encoding.to_core())
            );
        }
    }
}
