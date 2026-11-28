//! Common types and utilities

use pyo3::prelude::*;
use pyo3::types::PyModule;
use std::borrow::Cow;
use std::path::PathBuf;

use crate::enums::FileFormat;
use crate::ints;

/// Registers common types with the Python module
pub fn register(m: &Bound<'_, PyModule>) -> PyResult<()> {
    m.add_class::<RGBColor>()?;
    m.add_class::<Length>()?;
    m.add_function(wrap_pyfunction!(detect_file_format, m)?)?;
    m.add_function(wrap_pyfunction!(detect_file_format_from_bytes, m)?)?;
    Ok(())
}

/// RGB color representation
///
/// Represents a color in RGB format with values from 0-255.
#[pyclass(frozen, eq, hash, from_py_object, module = "litchi_py")]
#[derive(Clone, Debug, PartialEq, Eq, Hash)]
pub struct RGBColor {
    inner: litchi::RGBColor,
}

impl RGBColor {
    /// The text a property takes for this colour: `#RRGGBB`.
    pub(crate) fn prop_text(&self) -> String {
        format!(
            "#{:02X}{:02X}{:02X}",
            self.inner.r, self.inner.g, self.inner.b
        )
    }
}

#[pymethods]
impl RGBColor {
    /// Create a new RGB color
    ///
    /// Args:
    ///     r: Red component (0-255)
    ///     g: Green component (0-255)
    ///     b: Blue component (0-255)
    #[new]
    fn new(
        #[pyo3(from_py_with = ints::r)] r: u8,
        #[pyo3(from_py_with = ints::g)] g: u8,
        #[pyo3(from_py_with = ints::b)] b: u8,
    ) -> Self {
        RGBColor {
            inner: litchi::RGBColor::new(r, g, b),
        }
    }

    /// Red component (0-255)
    #[getter]
    fn r(&self) -> u8 {
        self.inner.r
    }

    /// Green component (0-255)
    #[getter]
    fn g(&self) -> u8 {
        self.inner.g
    }

    /// Blue component (0-255)
    #[getter]
    fn b(&self) -> u8 {
        self.inner.b
    }

    fn __str__(&self) -> String {
        format!("RGB({}, {}, {})", self.r(), self.g(), self.b())
    }

    fn __repr__(&self) -> String {
        format!("RGBColor({}, {}, {})", self.r(), self.g(), self.b())
    }
}

/// Length with units
///
/// Represents a measurement with associated units (EMUs, points, inches, etc.).
#[pyclass(frozen, eq, hash, from_py_object, module = "litchi_py")]
#[derive(Clone, Debug)]
pub struct Length {
    inner: litchi::Length,
}

/// Lengths are equal when their EMU counts are.
impl PartialEq for Length {
    fn eq(&self, other: &Self) -> bool {
        self.inner.emus() == other.inner.emus()
    }
}

impl Eq for Length {}

impl std::hash::Hash for Length {
    fn hash<H: std::hash::Hasher>(&self, state: &mut H) {
        self.inner.emus().hash(state);
    }
}

impl Length {
    /// The text a property takes for this length: its exact value in
    /// points (`12.5pt`), or in EMUs when it is not a whole hundredth of a
    /// point (`914401emu`).
    pub(crate) fn prop_text(&self) -> String {
        const EMU_PER_CENTIPOINT: i64 = 127;
        let emus = self.inner.emus();
        if emus % EMU_PER_CENTIPOINT == 0 {
            let centipoints = emus / EMU_PER_CENTIPOINT;
            let (whole, fraction) = (centipoints / 100, (centipoints % 100).abs());
            let sign = if centipoints < 0 && whole == 0 {
                "-"
            } else {
                ""
            };
            match fraction {
                0 => format!("{sign}{whole}pt"),
                f if f % 10 == 0 => format!("{sign}{whole}.{}pt", f / 10),
                f => format!("{sign}{whole}.{f:02}pt"),
            }
        } else {
            format!("{emus}emu")
        }
    }
}

#[pymethods]
impl Length {
    /// Create a length from EMUs (English Metric Units)
    ///
    /// Args:
    ///     emus: Length in EMUs (914400 EMUs = 1 inch)
    #[staticmethod]
    fn from_emus(#[pyo3(from_py_with = ints::emus)] emus: i64) -> Self {
        Length {
            inner: litchi::Length::from_emus(emus),
        }
    }

    /// Create a length from points
    ///
    /// Args:
    ///     points: Length in points (72 points = 1 inch)
    #[staticmethod]
    fn from_points(points: f64) -> Self {
        Length {
            inner: litchi::Length::from_inches(points / 72.0),
        }
    }

    /// Create a length from inches
    ///
    /// Args:
    ///     inches: Length in inches
    #[staticmethod]
    fn from_inches(inches: f64) -> Self {
        Length {
            inner: litchi::Length::from_inches(inches),
        }
    }

    /// Convert to EMUs
    fn to_emus(&self) -> i64 {
        self.inner.emus()
    }

    /// Convert to points
    fn to_points(&self) -> f64 {
        self.inner.points()
    }

    /// Convert to inches
    fn to_inches(&self) -> f64 {
        self.inner.inches()
    }

    fn __str__(&self) -> String {
        format!("{:.2} pt", self.to_points())
    }

    fn __repr__(&self) -> String {
        format!("Length({} EMUs)", self.to_emus())
    }
}

/// Detect file format from file path
///
/// Detection reads the file's content; the file name is not consulted.
/// The GIL is released while the file is read.
///
/// Args:
///     path: Path to the file
///
/// Returns:
///     The detected FileFormat, or None if format cannot be determined
#[pyfunction]
fn detect_file_format(py: Python<'_>, path: PathBuf) -> PyResult<Option<FileFormat>> {
    py.detach(|| {
        litchi::detect_file_format(&path, &litchi::common::detection::SourceLimits::default())
    })
    .map(FileFormat::from_core)
    .transpose()
    .map_err(PyErr::from)
}

/// Detect file format from bytes
///
/// The GIL is released while the bytes are inspected.
///
/// Args:
///     data: File content as bytes
///
/// Returns:
///     The detected FileFormat, or None if format cannot be determined
#[pyfunction]
fn detect_file_format_from_bytes(py: Python<'_>, data: &[u8]) -> PyResult<Option<FileFormat>> {
    py.detach(|| {
        litchi::detect_file_format_from_bytes(
            data,
            &litchi::common::detection::SourceLimits::default(),
        )
    })
    .map(FileFormat::from_core)
    .transpose()
    .map_err(PyErr::from)
}

/// A `repr()` preview of `text`: the text itself when it has at most
/// `limit` characters, otherwise its first `limit` characters and `...`.
///
/// The cut is counted in characters, as Python slices a `str`, so it never
/// falls inside a multi-byte character.
pub(crate) fn preview(text: &str, limit: usize) -> Cow<'_, str> {
    match text.char_indices().nth(limit) {
        Some((end, _)) => Cow::Owned(format!("{}...", &text[..end])),
        None => Cow::Borrowed(text),
    }
}

#[cfg(test)]
mod tests {
    use super::preview;

    #[test]
    fn preview_cuts_at_a_character_boundary() {
        assert_eq!(preview("short", 30), "short");
        assert_eq!(preview(&"a".repeat(30), 30), "a".repeat(30));
        assert_eq!(
            preview(&"a".repeat(31), 30),
            format!("{}...", "a".repeat(30))
        );
        // Two-byte letters: a byte cut at 30 would split the 16th letter.
        let russian = "Привет мир, это длинный абзац текста";
        assert_eq!(
            preview(russian, 30),
            format!("{}...", russian.chars().take(30).collect::<String>())
        );
        assert_eq!(preview("😀😀😀", 2), "😀😀...");
    }
}
