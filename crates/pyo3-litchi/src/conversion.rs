//! Python records and option helpers for cross-format conversion.

use std::collections::BTreeMap;

use pyo3::prelude::*;
use pyo3::types::{PyModule, PyString};

use crate::enums::{
    Category, ChartFeature, FileFormat, ImageKind, LocationKind, OnLoss, PropertyGroup, ReasonKind,
    Severity, ShapeContainerKind, Story, TargetLimit,
};

/// Registers conversion result records.
pub fn register(m: &Bound<'_, PyModule>) -> PyResult<()> {
    m.add_class::<ConversionShapeContainer>()?;
    m.add_class::<ConversionLocation>()?;
    m.add_class::<ConversionReason>()?;
    m.add_class::<ConversionFinding>()?;
    m.add_class::<ConversionReport>()?;
    m.add_class::<Converted>()?;
    m.add_class::<Exported>()?;
    Ok(())
}

/// The typed source container of a shape location.
#[pyclass(frozen, eq, get_all, module = "litchi_py")]
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct ConversionShapeContainer {
    /// The container kind.
    kind: ShapeContainerKind,
    /// The zero-based container index, when the kind has one.
    index: Option<usize>,
    /// Debug detail retained only for a future core variant.
    detail: Option<String>,
}

impl ConversionShapeContainer {
    fn from_core(container: litchi_convert::ShapeContainer) -> Self {
        use litchi_convert::ShapeContainer as Core;
        match container {
            Core::Document => Self {
                kind: ShapeContainerKind::Document,
                index: None,
                detail: None,
            },
            Core::Sheet(index) => Self {
                kind: ShapeContainerKind::Sheet,
                index: Some(index),
                detail: None,
            },
            Core::Slide(index) => Self {
                kind: ShapeContainerKind::Slide,
                index: Some(index),
                detail: None,
            },
            Core::Master(index) => Self {
                kind: ShapeContainerKind::Master,
                index: Some(index),
                detail: None,
            },
            Core::Layout(index) => Self {
                kind: ShapeContainerKind::Layout,
                index: Some(index),
                detail: None,
            },
            Core::NotesPage(index) => Self {
                kind: ShapeContainerKind::NotesPage,
                index: Some(index),
                detail: None,
            },
            _ => Self {
                kind: ShapeContainerKind::Unknown,
                index: None,
                detail: Some(format!("{container:?}")),
            },
        }
    }
}

/// A source location with a typed discriminant and payload fields.
#[pyclass(frozen, eq, get_all, module = "litchi_py")]
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct ConversionLocation {
    /// The location variant.
    kind: LocationKind,
    /// The word-processing story, when this is a paragraph or note.
    story: Option<Story>,
    /// A general zero-based index, when the variant uses one.
    index: Option<usize>,
    /// The worksheet index.
    sheet: Option<usize>,
    /// The table index.
    table: Option<usize>,
    /// The zero-based row.
    row: Option<usize>,
    /// The zero-based column.
    column: Option<usize>,
    /// The first row of an inclusive range.
    first_row: Option<usize>,
    /// The first column of an inclusive range.
    first_column: Option<usize>,
    /// The last row of an inclusive range.
    last_row: Option<usize>,
    /// The last column of an inclusive range.
    last_column: Option<usize>,
    /// The shape's source container.
    container: Option<ConversionShapeContainer>,
    /// The slide index for a notes-page location.
    slide: Option<usize>,
    /// First source BIFF record offset in the workbook stream.
    offset: Option<usize>,
    /// Source BIFF record number, when known.
    record_type: Option<u16>,
    /// Number of represented source records.
    count: Option<u32>,
    /// Translation decision for these source records.
    description: Option<String>,
    /// Debug detail retained only for a future core variant.
    detail: Option<String>,
}

impl ConversionLocation {
    fn empty(kind: LocationKind) -> Self {
        Self {
            kind,
            story: None,
            index: None,
            sheet: None,
            table: None,
            row: None,
            column: None,
            first_row: None,
            first_column: None,
            last_row: None,
            last_column: None,
            container: None,
            slide: None,
            offset: None,
            record_type: None,
            count: None,
            description: None,
            detail: None,
        }
    }

    fn from_core(location: litchi_convert::Location) -> Self {
        use litchi_convert::Location as Core;
        match location {
            Core::BiffRecords {
                offset,
                record_type,
                count,
                description,
            } => Self {
                offset: Some(offset),
                record_type,
                count: Some(count),
                description: Some(description.to_owned()),
                ..Self::empty(LocationKind::BiffRecords)
            },
            Core::Document => Self::empty(LocationKind::Document),
            Core::Paragraph { story, index } => Self {
                story: Some(Story::from_core(story)),
                index: Some(index),
                detail: (Story::from_core(story) == Story::Unknown)
                    .then(|| format!("story={story:?}")),
                ..Self::empty(LocationKind::Paragraph)
            },
            Core::Table { index } => Self {
                index: Some(index),
                ..Self::empty(LocationKind::Table)
            },
            Core::TableCell { table, row, column } => Self {
                table: Some(table),
                row: Some(row),
                column: Some(column),
                ..Self::empty(LocationKind::TableCell)
            },
            Core::Section { index } => Self {
                index: Some(index),
                ..Self::empty(LocationKind::Section)
            },
            Core::Note { story, index } => Self {
                story: Some(Story::from_core(story)),
                index: Some(index),
                detail: (Story::from_core(story) == Story::Unknown)
                    .then(|| format!("story={story:?}")),
                ..Self::empty(LocationKind::Note)
            },
            Core::Sheet { sheet } => Self {
                sheet: Some(sheet),
                ..Self::empty(LocationKind::Sheet)
            },
            Core::Cell { sheet, row, column } => Self {
                sheet: Some(sheet),
                row: Some(row as usize),
                column: Some(column as usize),
                ..Self::empty(LocationKind::Cell)
            },
            Core::Range {
                sheet,
                first_row,
                first_column,
                last_row,
                last_column,
            } => Self {
                sheet: Some(sheet),
                first_row: Some(first_row as usize),
                first_column: Some(first_column as usize),
                last_row: Some(last_row as usize),
                last_column: Some(last_column as usize),
                ..Self::empty(LocationKind::Range)
            },
            Core::Row { sheet, row } => Self {
                sheet: Some(sheet),
                row: Some(row as usize),
                ..Self::empty(LocationKind::Row)
            },
            Core::Column { sheet, column } => Self {
                sheet: Some(sheet),
                column: Some(column as usize),
                ..Self::empty(LocationKind::Column)
            },
            Core::SheetObject { sheet, index } => Self {
                sheet: Some(sheet),
                index: Some(index),
                ..Self::empty(LocationKind::SheetObject)
            },
            Core::DefinedName { index } => Self {
                index: Some(index),
                ..Self::empty(LocationKind::DefinedName)
            },
            Core::Slide { slide } => Self {
                slide: Some(slide),
                ..Self::empty(LocationKind::Slide)
            },
            Core::Master { index } => Self {
                index: Some(index),
                ..Self::empty(LocationKind::Master)
            },
            Core::Layout { index } => Self {
                index: Some(index),
                ..Self::empty(LocationKind::Layout)
            },
            Core::NotesPage { slide } => Self {
                slide: Some(slide),
                ..Self::empty(LocationKind::NotesPage)
            },
            Core::Shape { container, index } => Self {
                container: Some(ConversionShapeContainer::from_core(container)),
                index: Some(index),
                ..Self::empty(LocationKind::Shape)
            },
            Core::Image { index } => Self {
                index: Some(index),
                ..Self::empty(LocationKind::Image)
            },
            _ => Self {
                detail: Some(format!("{location:?}")),
                ..Self::empty(LocationKind::Unknown)
            },
        }
    }
}

/// A typed reason and its payload for a conversion finding.
#[pyclass(frozen, eq, get_all, module = "litchi_py")]
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct ConversionReason {
    /// The reason variant.
    kind: ReasonKind,
    /// Filename extension that can carry the source feature.
    extension: Option<String>,
    /// Unmapped BIFF chart content.
    chart_feature: Option<ChartFeature>,
    /// The target ceiling for an `ExceedsTargetLimit` finding.
    limit: Option<TargetLimit>,
    /// The observed value, required attribute count or producer-supplied value.
    value: Option<u64>,
    /// The largest value accepted by the target.
    maximum: Option<u64>,
    /// Zero-based source PivotCache index for a saved-records limit.
    cache_index: Option<u16>,
    /// Number of affected PivotTable formatting or selection rules.
    count: Option<u32>,
    /// The ignored producer field or qualified unmapped source item.
    field: Option<String>,
    /// The unreadable property-set stream or the omitted compound-file entry.
    stream: Option<String>,
    /// The property group an `UnreadableStream` finding dropped.
    dropped: Option<PropertyGroup>,
    /// The source image encoding, when applicable.
    source_image: Option<ImageKind>,
    /// The target image encoding, when applicable.
    target_image: Option<ImageKind>,
    /// The PivotTable explanation, or debug detail for an unknown variant.
    detail: Option<String>,
}

impl ConversionReason {
    fn from_core(reason: &litchi_convert::Reason) -> Self {
        use litchi_convert::Reason as Core;
        let kind = ReasonKind::from_core(reason);
        let mut result = Self {
            kind,
            extension: None,
            chart_feature: None,
            limit: None,
            value: None,
            maximum: None,
            cache_index: None,
            count: None,
            field: None,
            stream: None,
            dropped: None,
            source_image: None,
            target_image: None,
            detail: None,
        };
        match reason {
            Core::RequiresXlsm { extension } => result.extension = Some((*extension).to_owned()),
            Core::ChartFeature { feature } => {
                result.chart_feature = Some(ChartFeature::from_core(*feature))
            },
            Core::ExceedsTargetLimit {
                limit,
                value,
                maximum,
            } => {
                result.limit = Some(TargetLimit::from_core(*limit));
                result.value = Some(*value);
                result.maximum = Some(*maximum);
                if result.limit == Some(TargetLimit::Unknown) {
                    result.detail = Some(format!("limit={limit:?}"));
                }
            },
            Core::ProducerOptionalValueIgnored { field, value } => {
                result.field = Some((*field).to_owned());
                result.value = Some(u64::from(*value));
            },
            Core::AssumedImageDpi { dpi } => result.value = Some(u64::from(*dpi)),
            Core::PivotCacheRecordsAttributeLimit {
                cache_index,
                required,
                maximum,
            } => {
                result.cache_index = Some(*cache_index);
                result.value = Some(*required as u64);
                result.maximum = Some(*maximum as u64);
            },
            Core::PivotFormattingRules { count } | Core::PivotSelectionRules { count } => {
                result.count = Some(u32::from(*count));
            },
            Core::PivotTable { detail } => result.detail = Some((*detail).to_owned()),
            Core::UnmappedSourceItem { name } => result.field = Some(name.clone()),
            Core::FormattingProperty { name, count } => {
                result.field = Some((*name).to_owned());
                result.count = Some(*count);
            },
            Core::OmittedCompoundEntry { name } => result.stream = Some(name.clone()),
            Core::UnreadableStream { stream, dropped } => {
                result.stream = Some((*stream).to_owned());
                result.dropped = Some(PropertyGroup::from_core(*dropped));
                if result.dropped == Some(PropertyGroup::Unknown) {
                    result.detail = Some(format!("dropped={dropped:?}"));
                }
            },
            Core::Transcoded { from, to } => {
                result.source_image = Some(ImageKind::from_core(*from));
                result.target_image = Some(ImageKind::from_core(*to));
                if result.source_image == Some(ImageKind::Unknown)
                    || result.target_image == Some(ImageKind::Unknown)
                {
                    result.detail = Some(format!("from={from:?}, to={to:?}"));
                }
            },
            Core::ImageConversionFailed { from } | Core::ImageDroppedByPolicy { from } => {
                result.source_image = Some(ImageKind::from_core(*from));
                if result.source_image == Some(ImageKind::Unknown) {
                    result.detail = Some(format!("from={from:?}"));
                }
            },
            _ if kind == ReasonKind::Unknown => {
                result.detail = Some(format!("{reason:?}"));
            },
            _ => {},
        }
        result
    }
}

/// One fidelity finding emitted by a conversion.
#[pyclass(frozen, eq, get_all, module = "litchi_py")]
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct ConversionFinding {
    /// The content family affected.
    category: Category,
    /// The severity of the finding.
    severity: Severity,
    /// The typed source location.
    location: ConversionLocation,
    /// The reason for the finding.
    reason: ConversionReason,
    /// Debug detail retained only for a future core category variant.
    detail: Option<String>,
}

impl ConversionFinding {
    pub(crate) fn from_core(finding: &litchi_convert::Finding) -> Self {
        let category = Category::from_core(finding.category);
        Self {
            category,
            severity: Severity::from_core(finding.severity),
            location: ConversionLocation::from_core(finding.location),
            reason: ConversionReason::from_core(&finding.reason),
            detail: (category == Category::Unknown)
                .then(|| format!("category={:?}", finding.category)),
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
    /// Number of faithfully converted constructs by category.
    converted: BTreeMap<Category, u64>,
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
            converted: report
                .converted_counts()
                .map(|(category, count)| (Category::from_core(category), count))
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
    verify_output: bool,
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
        .verify_output(verify_output)
        .limits(limits)
}

/// Accept a format member or parse a textual conversion target with the public enum.
pub(crate) fn target(object: &Bound<'_, PyAny>) -> PyResult<FileFormat> {
    if let Ok(name) = object.cast::<PyString>() {
        return FileFormat::class(object.py())?
            .call_method1("parse", (name,))?
            .extract();
    }
    object.extract()
}

#[cfg(test)]
mod tests {
    use super::*;
    use litchi_convert::{Reason, TargetLimit as CoreLimit};

    #[test]
    fn pivot_limits_retain_the_source_cache_and_attribute_counts() {
        let records = ConversionReason::from_core(&Reason::PivotCacheRecordsAttributeLimit {
            cache_index: 3,
            required: 900,
            maximum: 800,
        });
        assert_eq!(records.kind, ReasonKind::PivotCacheRecordsAttributeLimit);
        assert_eq!(records.cache_index, Some(3));
        assert_eq!((records.value, records.maximum), (Some(900), Some(800)));

        for (limit, expected) in [
            (
                CoreLimit::PivotCacheDefinitionAttributes,
                TargetLimit::PivotCacheDefinitionAttributes,
            ),
            (
                CoreLimit::PivotTableAttributes,
                TargetLimit::PivotTableAttributes,
            ),
        ] {
            let reason = ConversionReason::from_core(&Reason::ExceedsTargetLimit {
                limit,
                value: 500,
                maximum: 400,
            });
            assert_eq!(reason.limit, Some(expected));
            assert_eq!((reason.value, reason.maximum), (Some(500), Some(400)));
            assert_eq!(reason.detail, None);
        }
    }

    #[test]
    fn pivot_format_and_selection_losses_retain_their_rule_counts() {
        for (source, kind, count) in [
            (
                Reason::PivotFormattingRules { count: 2 },
                ReasonKind::PivotFormattingRules,
                Some(2),
            ),
            (
                Reason::PivotSelectionRules { count: 1 },
                ReasonKind::PivotSelectionRules,
                Some(1),
            ),
            (Reason::PivotCellStyles, ReasonKind::PivotCellStyles, None),
            (Reason::PivotTableStyle, ReasonKind::PivotTableStyle, None),
        ] {
            let reason = ConversionReason::from_core(&source);
            assert_eq!((reason.kind, reason.count), (kind, count));
        }
    }
}
