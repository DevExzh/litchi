//! Python records and option helpers for cross-format conversion.

use pyo3::prelude::*;
use pyo3::types::PyModule;

use crate::enums::{FileFormat, OnLoss};

/// Registers conversion result records.
pub fn register(m: &Bound<'_, PyModule>) -> PyResult<()> {
    m.add_class::<ConversionFinding>()?;
    m.add_class::<ConversionReport>()?;
    m.add_class::<Converted>()?;
    m.add_class::<Exported>()?;
    Ok(())
}

/// One fidelity finding emitted by a conversion.
#[pyclass(frozen, eq, get_all, module = "litchi_py")]
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct ConversionFinding {
    /// The content family affected.
    category: String,
    /// The severity of the finding.
    severity: String,
    /// The source location, in the converter's stable display form.
    location: String,
    /// The reason for the finding.
    reason: String,
}

impl ConversionFinding {
    pub(crate) fn from_core(finding: &litchi_convert::Finding) -> Self {
        Self {
            category: format!("{:?}", finding.category),
            severity: format!("{:?}", finding.severity),
            location: format!("{:?}", finding.location),
            reason: format!("{:?}", finding.reason),
        }
    }
}

#[pymethods]
impl ConversionFinding {
    fn __repr__(&self) -> String {
        format!(
            "ConversionFinding(category={:?}, severity={:?}, location={:?}, reason={:?})",
            self.category, self.severity, self.location, self.reason
        )
    }
}

/// The typed fidelity result returned by ``File.export`` and ``File.convert_to``.
#[pyclass(frozen, eq, get_all, module = "litchi_py")]
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct ConversionReport {
    /// Whether no degraded or dropped content was reported.
    lossless: bool,
    /// Whether any content was dropped.
    has_dropped: bool,
    /// Findings counted but omitted by the configured finding limit.
    omitted_findings: u64,
    /// Findings in observation order.
    findings: Vec<ConversionFinding>,
}

impl ConversionReport {
    pub(crate) fn from_core(report: &litchi_convert::Report) -> Self {
        Self {
            lossless: report.is_lossless(),
            has_dropped: report.has_dropped(),
            omitted_findings: report.omitted_findings(),
            findings: report
                .findings()
                .iter()
                .map(ConversionFinding::from_core)
                .collect(),
        }
    }
}

/// The in-memory result of converting a ``File``.
#[pyclass(frozen, eq, get_all, module = "litchi_py")]
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct Converted {
    /// Serialized target bytes.
    output: Vec<u8>,
    /// Target format.
    target: FileFormat,
    /// Fidelity report.
    report: ConversionReport,
}

impl Converted {
    pub(crate) fn from_core(converted: litchi::Converted) -> Result<Self, crate::errors::Failure> {
        Ok(Self {
            output: converted.output,
            target: FileFormat::from_core(converted.target)?,
            report: ConversionReport::from_core(&converted.report),
        })
    }
}

#[pymethods]
impl Converted {
    fn __repr__(&self) -> String {
        format!(
            "Converted(target={:?}, bytes={})",
            self.target,
            self.output.len()
        )
    }
}

/// The on-disk result of exporting a ``File``.
#[pyclass(frozen, eq, get_all, module = "litchi_py")]
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct Exported {
    /// Destination path as text.
    path: String,
    /// Target format.
    target: FileFormat,
    /// Fidelity report.
    report: ConversionReport,
}

impl Exported {
    pub(crate) fn from_core(exported: litchi::Exported) -> Result<Self, crate::errors::Failure> {
        Ok(Self {
            path: exported.path.to_string_lossy().into_owned(),
            target: FileFormat::from_core(exported.target)?,
            report: ConversionReport::from_core(&exported.report),
        })
    }
}

#[pymethods]
impl Exported {
    fn __repr__(&self) -> String {
        format!("Exported(path={:?}, target={:?})", self.path, self.target)
    }
}

#[pymethods]
impl ConversionReport {
    fn __repr__(&self) -> String {
        format!(
            "ConversionReport(lossless={}, has_dropped={}, findings={}, omitted_findings={})",
            self.lossless,
            self.has_dropped,
            self.findings.len(),
            self.omitted_findings
        )
    }
}

/// Convert Python options into the Rust converter options.
pub(crate) fn options(
    on_loss: OnLoss,
    max_input_bytes: Option<u64>,
    max_output_bytes: Option<u64>,
    max_findings: Option<usize>,
    max_xml_attributes: Option<usize>,
) -> litchi_convert::Options {
    let mut limits = litchi_convert::Limits::new();
    if let Some(value) = max_input_bytes {
        limits = limits.max_input_bytes(value);
    }
    if let Some(value) = max_output_bytes {
        limits = limits.max_output_bytes(value);
    }
    if let Some(value) = max_findings {
        limits = limits.max_findings(value);
    }
    if let Some(value) = max_xml_attributes {
        limits = limits.max_xml_attributes(value);
    }
    litchi_convert::Options::new()
        .on_loss(on_loss.to_core())
        .limits(limits)
}

/// Convert a Python target and options into a Rust options tuple.
pub(crate) fn target(target: FileFormat) -> litchi::FileFormat {
    target.to_core()
}
