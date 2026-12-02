//! Python exceptions: the unified error's code, message, suggestion and item
//! raised as the `LitchiError` subclass of its family.
//!
//! The classes are defined in Python (`litchi_py._errors`), because a pyo3
//! class can extend only one native base and the I/O family must extend both
//! `LitchiError` and `OSError`; `error_class` there maps each `ErrorCode` to
//! its family. A [`Failure`] is plain Rust data, built with or without the
//! GIL, and becomes the exception only when it reaches Python.

use std::borrow::Cow;

use litchi::error::{Remedy, Source};
use litchi::{Code, FileFormat};
use pyo3::prelude::*;
use pyo3::sync::PyOnceLock;
use pyo3::types::PyType;

use crate::enums::ErrorCode;

/// `litchi_py._errors.error_class`, imported once.
fn error_class(py: Python<'_>) -> PyResult<&Bound<'_, PyAny>> {
    static FUNCTION: PyOnceLock<Py<PyAny>> = PyOnceLock::new();
    FUNCTION
        .get_or_try_init(py, || {
            Ok::<_, PyErr>(
                py.import("litchi_py._errors")?
                    .getattr("error_class")?
                    .unbind(),
            )
        })
        .map(|function| function.bind(py))
}

/// The opener a failure came from, for suggestions that name the opener a
/// caller should use instead.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) enum Opener {
    Document,
    Presentation,
    Workbook,
}

impl Opener {
    /// The opener that reads `format`, if any does. ODM and OTH read as
    /// documents through the ODT adapter; the OpenDocument object
    /// formats belong to none of the three families.
    fn of(format: FileFormat) -> Option<Self> {
        match format {
            FileFormat::Doc
            | FileFormat::Docx
            | FileFormat::Rtf
            | FileFormat::Odt
            | FileFormat::Oth
            | FileFormat::Odm
            | FileFormat::Pages => Some(Self::Document),
            FileFormat::Ppt | FileFormat::Pptx | FileFormat::Odp | FileFormat::Keynote => {
                Some(Self::Presentation)
            },
            FileFormat::Xls
            | FileFormat::Xlsx
            | FileFormat::Xlsb
            | FileFormat::Ods
            | FileFormat::Numbers => Some(Self::Workbook),
            _ => None,
        }
    }

    fn name(self) -> &'static str {
        match self {
            Self::Document => "Document.open",
            Self::Presentation => "Presentation.open",
            Self::Workbook => "Workbook.open",
        }
    }
}

/// An error on its way to Python: the unified code, its family class, the
/// message and a suggestion a Python caller can act on.
///
/// Plain Rust data, so it can be built while the GIL is released.
#[derive(Clone, Debug)]
pub(crate) struct Failure {
    code: Code,
    message: Cow<'static, str>,
    suggestion: Option<Cow<'static, str>>,
    item: Option<usize>,
}

/// Python callers cannot unlock a document yet: the bindings expose no
/// password entry point.
const PROTECTED_SUGGESTION: &str = "remove the password in the application that created the file; litchi_py cannot unlock encrypted documents yet";

/// The Python form of Rust's suggestion for an edit of a signed document.
const SIGNED_SUGGESTION: &str = "remove the signature explicitly with File.unsign() before editing; the first write then publishes the document without it";

/// The Python form of the advice to convert a read-only document to
/// `target` and edit the copy.
fn convert_suggestion(target: FileFormat) -> Cow<'static, str> {
    match target {
        FileFormat::Docx => Cow::Borrowed(
            "convert the document to DOCX with File.export or File.convert_to(FileFormat.Docx) and edit the copy",
        ),
        FileFormat::Xlsx => Cow::Borrowed(
            "convert the workbook to XLSX with File.export or File.convert_to(FileFormat.Xlsx) and edit the copy",
        ),
        FileFormat::Pptx => Cow::Borrowed(
            "convert the presentation to PPTX with File.export or File.convert_to(FileFormat.Pptx) and edit the copy",
        ),
        // `FileFormat` members carry the Rust variant names.
        _ => Cow::Owned(format!(
            "convert the file to {} with File.export or File.convert_to(FileFormat.{target:?}) and edit the copy",
            format!("{target:?}").to_ascii_uppercase()
        )),
    }
}

/// The keyword of `File.convert_to` and `File.export` that raises the
/// conversion bound `source` exceeded, if it is one.
fn conversion_limit(source: &Source) -> Option<Cow<'static, str>> {
    let Source::Conversion(litchi_convert::Error::LimitExceeded { limit, .. }) = source else {
        return None;
    };
    match limit {
        litchi_convert::LimitKind::InputBytes => {
            Some("raise max_input_bytes if the input is trusted".into())
        },
        litchi_convert::LimitKind::OutputBytes => {
            Some("raise max_output_bytes if the output size is acceptable".into())
        },
        _ => None,
    }
}

/// The keyword that raises the bound a [`Remedy::RaiseLimit`] error names,
/// when `litchi_py` takes one.
fn limit_keyword(error: &litchi::Error) -> Option<Cow<'static, str>> {
    use litchi::error::LimitOption;
    use litchi::xls::ExternalLinkLimitKind;
    match error.limit_option()? {
        LimitOption::XlsExternalLink(ExternalLinkLimitKind::ExternalSheets) => Some(
            "raise xls_max_external_sheets of litchi_py.open or open_bytes if the input is trusted"
                .into(),
        ),
        LimitOption::XlsExternalLink(ExternalLinkLimitKind::CachedCells) => Some(
            "raise xls_max_cached_cells of litchi_py.open or open_bytes if the input is trusted"
                .into(),
        ),
        LimitOption::XlsxXmlAttributes => Some(
            "pass a larger xlsx_xml_attribute_limit to File.save or File.save_as if the output size is acceptable"
                .into(),
        ),
        _ => None,
    }
}

impl Failure {
    /// A failure with `code` and `message` and no suggestion.
    pub(crate) fn new(code: Code, message: impl Into<Cow<'static, str>>) -> Self {
        Self {
            code,
            message: message.into(),
            suggestion: None,
            item: None,
        }
    }

    /// A read failure of an opened file.
    pub(crate) fn read(error: &litchi::Error) -> Self {
        let mut failure = Self::new(error.code(), error.message().to_owned());
        failure.item = error.item();
        failure.suggestion = match (error.code(), error.remedy()) {
            // Rust names its conversion methods; Python's have the same
            // names on `File`.
            (_, Some(Remedy::Convert(target))) => Some(convert_suggestion(target)),
            // Rust's suggestions name Rust APIs: `Signed::unsign`, which
            // `File.unsign()` exposes, and `Locked::unlock`, which the
            // bindings do not expose yet.
            (Code::DocumentProtected, _) => match error.suggestion() {
                Some(text) if text.contains("unsign") => Some(SIGNED_SUGGESTION.into()),
                Some(text) if !text.contains("unlock") => Some(text.to_owned().into()),
                _ => Some(PROTECTED_SUGGESTION.into()),
            },
            // A fixed bound's advice names no API: it says what to reduce.
            (Code::LimitExceeded, Some(Remedy::FixedLimit)) => {
                error.suggestion().map(|text| text.to_owned().into())
            },
            // A conversion bound is a keyword of `File.convert_to` and
            // `File.export`, and the bounds `limit_keyword` names are
            // keywords of the opener or of `File.save`. Every other limit
            // is raised by a Rust option `litchi_py` does not take, so its
            // default stands.
            (Code::LimitExceeded, Some(Remedy::RaiseLimit)) => {
                limit_keyword(error).or_else(|| conversion_limit(error.leaf()))
            },
            (Code::LimitExceeded, _) => None,
            _ => error.suggestion().map(|text| text.to_owned().into()),
        };
        failure
    }

    /// A failure of `opener`: an open, or the family check that follows it.
    /// A refusal that detected another family's format names the opener
    /// that reads it.
    pub(crate) fn open(error: &litchi::Error, opener: Opener) -> Self {
        let mut failure = Self::read(error);
        if error.code() == Code::UnsupportedFormat
            && let Some(detected) = error.detected()
        {
            failure.suggestion = match Opener::of(detected) {
                Some(right) if right != opener => {
                    Some(format!("open it with {}", right.name()).into())
                },
                // A format of this family whose reader this build lacks
                // keeps the build hint.
                Some(_) => failure.suggestion,
                None => None,
            };
        }
        failure
    }

    /// A call on a `File` after its `close()`.
    pub(crate) fn closed() -> Self {
        Self::new(Code::FileRequired, "the file is closed")
            .with_suggestion("open it again with litchi_py.open")
    }

    /// An argument a Python caller passed that the call cannot take.
    pub(crate) fn argument(message: impl Into<Cow<'static, str>>) -> Self {
        Self::new(Code::InvalidArgument, message)
    }

    /// The same failure, attributed to the zero-based batch item or edit
    /// operation `item`.
    pub(crate) fn with_item(mut self, item: usize) -> Self {
        self.item = Some(item);
        self
    }

    /// The error code.
    pub(crate) const fn code(&self) -> Code {
        self.code
    }

    /// The message.
    pub(crate) fn message(&self) -> &str {
        &self.message
    }

    /// The suggestion, if any.
    pub(crate) fn suggestion(&self) -> Option<&str> {
        self.suggestion.as_deref()
    }

    /// The failure as a unified error, for a Rust closure that must return
    /// one (`litchi::File::edit`).
    pub(crate) fn into_error(self) -> litchi::Error {
        let error = litchi::Error::new(self.code, self.message);
        match self.suggestion {
            Some(suggestion) => error.with_suggestion(suggestion),
            None => error,
        }
    }

    /// The same failure with `suggestion`.
    pub(crate) fn with_suggestion(mut self, suggestion: impl Into<Cow<'static, str>>) -> Self {
        self.suggestion = Some(suggestion.into());
        self
    }

    /// A detected format these bindings have no `FileFormat` value for: a
    /// format a newer Litchi added before the bindings learned it.
    pub(crate) fn unknown_format(format: FileFormat) -> Self {
        Self::new(
            Code::InternalError,
            format!(
                "Litchi detected {format:?}, which this build of litchi_py has no FileFormat value for"
            ),
        )
    }

    /// The Python exception.
    pub(crate) fn into_pyerr(self, py: Python<'_>) -> PyErr {
        let raise = || -> PyResult<Bound<'_, PyAny>> {
            let code = ErrorCode(self.code).into_pyobject(py)?;
            let class = error_class(py)?.call1((&code,))?.cast_into::<PyType>()?;
            class.call1((self.message, code, self.suggestion, self.item))
        };
        match raise() {
            Ok(instance) => PyErr::from_value(instance),
            Err(error) => error,
        }
    }
}

impl From<Failure> for PyErr {
    fn from(failure: Failure) -> Self {
        Python::attach(|py| failure.into_pyerr(py))
    }
}

/// Convert a unified read error to its Python exception.
pub(crate) fn to_py_err(error: litchi::Error) -> PyErr {
    Failure::read(&error).into()
}
