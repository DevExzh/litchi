//! The worksheet-feature transaction (a scoped transaction family).
//!
//! [`Edit`] stages record-level changes to a working copy of the Workbook
//! stream; [`Edit::commit`] publishes them as a new [`Package`] and an exact
//! [`Patch`] (both package images). Every record a change does not touch
//! keeps its bytes; an edit that changes nothing commits to the source
//! package itself.

use std::fmt;
use std::sync::Arc;

use super::encode::{self, HyperlinkSpec, Rule12, StyleSpec, ValidationSpec};
use super::equation::StagedStorage;
use super::read::{self, Features};
use super::stream::{
    self, AUTO_FILTER, AUTO_FILTER_INFO, AUTO_FILTER12, CF, CF_EX, CF12, COND_FMT, COND_FMT12,
    CONTINUE_FRT12, DV, DVAL, FILTER_MODE, Globals, HLINK, HLINK_TOOLTIP, HORIZONTAL_PAGE_BREAKS,
    Sheet, VERTICAL_PAGE_BREAKS, u16_at, u32_at,
};
use super::{Area, FeatureSet};
use crate::Package;
use litchi_core::edit::RefusalKind;
use litchi_ole_common::object::{
    Limits as ObjectLimits, OpenOptions as ObjectOpenOptions, Package as ObjectPackage, Target,
    Targets,
};

pub use super::PageBreak;
pub use encode::{HyperlinkSpec as Hyperlink, StyleSpec as Style, ValidationSpec as Validation};
#[cfg(feature = "equation")]
pub use objects::EquationSource;
pub use objects::{
    Anchor, DrawingChange, EmbeddedObjectSpec as EmbeddedObject, EquationContent, EquationSpec,
    PictureSpec as Picture, ShapeGeometry, ShapeSpec as Shape,
};

mod appearance;
pub use appearance::{CellAppearance, ColumnFormat, FontChange, RichCell, RunEdit};
mod choices;
mod filter;
pub use filter::FilterColumn;
mod links;
mod merges;
pub use merges::{MergeChange, MergeIndex};
mod names;
mod page;
pub use page::{PageChange, PrintSettings};
mod pivot;
mod priority;
mod settings;
mod workbook;
pub use workbook::WorkbookSettings;
pub(crate) use workbook::inherit_calculation;

#[path = "objects.rs"]
mod objects;

/// A worksheet-feature edit limit dimension.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum LimitKind {
    /// Staged operations.
    Operations,
    /// Shapes in one worksheet drawing cluster.
    Shapes,
}

/// Typed errors of the worksheet-feature transaction. Messages carry no
/// authored content.
#[derive(Debug)]
#[non_exhaustive]
pub enum Error {
    /// The package could not be read, written or republished.
    Package(crate::package::Error),
    /// The source records are malformed, or a value is outside BIFF8 bounds.
    Records(crate::Error),
    /// A well-formed request this route refuses, classified by kind.
    Refused(litchi_core::edit::Refusal),
    /// A bound was exceeded.
    Limit {
        /// The dimension.
        kind: LimitKind,
        /// The observed amount.
        observed: usize,
        /// The maximum.
        maximum: usize,
    },
    /// A patch's source does not match the package receiving it.
    PatchConflict,
    /// A changed write of a signed workbook; remove the signature explicitly.
    Signed,
    /// An equation did not convert or render.
    #[cfg(feature = "equation")]
    Equation(litchi_equation::Error),
}

impl fmt::Display for Error {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::Package(error) => error.fmt(formatter),
            Self::Records(error) => error.fmt(formatter),
            Self::Refused(refusal) => refusal.fmt(formatter),
            Self::Limit {
                kind,
                observed,
                maximum,
            } => write!(
                formatter,
                "XLS worksheet-feature limit {kind:?}: {observed} exceeds {maximum}"
            ),
            Self::PatchConflict => formatter.write_str(
                "the worksheet-feature patch source does not match the package receiving it",
            ),
            Self::Signed => {
                formatter.write_str("changed worksheet features require explicit signature removal")
            },
            #[cfg(feature = "equation")]
            Self::Equation(error) => error.fmt(formatter),
        }
    }
}

impl std::error::Error for Error {
    fn source(&self) -> Option<&(dyn std::error::Error + 'static)> {
        match self {
            Self::Package(error) => Some(error),
            Self::Records(error) => Some(error),
            Self::Refused(_) | Self::Limit { .. } => None,
            Self::Signed | Self::PatchConflict => None,
            #[cfg(feature = "equation")]
            Self::Equation(error) => Some(error),
        }
    }
}

impl From<crate::package::Error> for Error {
    fn from(error: crate::package::Error) -> Self {
        Self::Package(error)
    }
}

impl From<crate::Error> for Error {
    fn from(error: crate::Error) -> Self {
        match error {
            crate::Error::Refused(refusal) => Self::Refused(refusal),
            crate::Error::PatchConflict { .. } => Self::PatchConflict,
            crate::Error::Signed => Self::Signed,
            other => Self::Records(other),
        }
    }
}

/// A content-free refusal of a worksheet-feature edit.
pub(crate) const fn refused(kind: RefusalKind, reason: &'static str) -> Error {
    Error::Refused(litchi_core::edit::Refusal::new(
        kind,
        "edit sheet features",
        reason,
    ))
}

/// The result type of the family.
pub type Result<T> = std::result::Result<T, Error>;

/// Content-free facts about one publication.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct Diagnostics {
    changed: bool,
    operations: usize,
}

impl Diagnostics {
    /// Whether the package bytes changed.
    #[must_use]
    pub const fn changed(self) -> bool {
        self.changed
    }

    /// The number of staged operations.
    #[must_use]
    pub const fn operation_count(self) -> usize {
        self.operations
    }
}

/// The exact package images before and after an edit.
#[derive(Clone)]
pub struct Patch {
    before: Arc<[u8]>,
    after: Arc<[u8]>,
}

impl fmt::Debug for Patch {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("Patch")
            .field("before_bytes", &self.before.len())
            .field("after_bytes", &self.after.len())
            .finish()
    }
}

impl Patch {
    /// The source package image.
    #[must_use]
    pub fn before(&self) -> &[u8] {
        &self.before
    }

    /// The published package image.
    #[must_use]
    pub fn after(&self) -> &[u8] {
        &self.after
    }

    /// Whether the images are equal.
    #[must_use]
    pub fn is_noop(&self) -> bool {
        Arc::ptr_eq(&self.before, &self.after) || self.before == self.after
    }

    /// The patch that undoes this one.
    #[must_use]
    pub fn inverse(&self) -> Self {
        Self {
            before: Arc::clone(&self.after),
            after: Arc::clone(&self.before),
        }
    }

    /// The bytes the patch retains.
    #[must_use]
    pub fn retained_bytes(&self) -> usize {
        if Arc::ptr_eq(&self.before, &self.after) {
            self.before.len()
        } else {
            self.before.len().saturating_add(self.after.len())
        }
    }
}

/// A published edit.
#[derive(Debug, Clone)]
pub struct Commit {
    package: Package,
    patch: Patch,
    diagnostics: Diagnostics,
}

impl Commit {
    /// The published package.
    #[must_use]
    pub const fn package(&self) -> &Package {
        &self.package
    }

    /// The exact patch.
    #[must_use]
    pub const fn patch(&self) -> &Patch {
        &self.patch
    }

    /// The publication facts.
    #[must_use]
    pub const fn diagnostics(&self) -> Diagnostics {
        self.diagnostics
    }

    /// The published package.
    #[must_use]
    pub fn into_package(self) -> Package {
        self.package
    }

    /// The published package and the patch.
    #[must_use]
    pub fn into_parts(self) -> (Package, Patch) {
        (self.package, self.patch)
    }
}

/// The staged features of one package.
pub struct Edit {
    base: Package,
    source: Option<Arc<[u8]>>,
    // A repair alone must never turn an unchanged transaction into a write.
    repaired: Option<Vec<u8>>,
    stream: Vec<u8>,
    operations: usize,
    /// Embedded-object storages published with the Workbook stream, by
    /// storage name.
    storages: Vec<(String, StagedStorage)>,
    removed_cache: Option<u16>,
}

impl fmt::Debug for Edit {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("Edit")
            .field("operations", &self.operations)
            .finish_non_exhaustive()
    }
}

const MAX_OPERATIONS: usize = 4_096;

/// The full extent of a row break (`max` column) and of a column break.
const LAST_COLUMN: u16 = 255;
const LAST_ROW: u16 = 65_535;

impl Edit {
    pub(super) fn new(base: &Package) -> Result<Self> {
        if base.is_encrypted() {
            return Err(Error::Package(crate::package::Error::EncryptionPolicy));
        }
        Ok(Self {
            base: base.clone(),
            source: None,
            repaired: None,
            stream: Vec::new(),
            operations: 0,
            storages: Vec::new(),
            removed_cache: None,
        })
    }

    /// Materialize and validate the Workbook stream on first use.
    ///
    /// The source and mutable copy are installed together only after the
    /// global record parse succeeds, so a failed first operation leaves the
    /// edit retryable.
    pub(super) fn ensure_ready(&mut self) -> Result<()> {
        if self.source.is_some() {
            return Ok(());
        }
        let source = self.base.workbook_stream()?;
        Globals::parse(&source)?;
        self.repaired = stream::repair_legacy_index(&source);
        let stream = self.repaired.as_deref().unwrap_or(&source).to_vec();
        self.source = Some(source);
        self.stream = stream;
        Ok(())
    }

    fn next_operation(&self) -> Result<usize> {
        if self.operations >= MAX_OPERATIONS {
            return Err(Error::Limit {
                kind: LimitKind::Operations,
                observed: self.operations + 1,
                maximum: MAX_OPERATIONS,
            });
        }
        Ok(self.operations + 1)
    }

    fn step(&mut self) -> Result<()> {
        self.operations += 1;
        if self.operations > MAX_OPERATIONS {
            return Err(Error::Limit {
                kind: LimitKind::Operations,
                observed: self.operations,
                maximum: MAX_OPERATIONS,
            });
        }
        Ok(())
    }

    fn sheet(&self, sheet: usize) -> Result<(Globals, Sheet)> {
        let globals = Globals::parse(&self.stream)?;
        let start = globals.worksheet(sheet)?;
        let layout = Sheet::parse(&self.stream, start)?;
        Ok((globals, layout))
    }

    /// The staged features of the worksheet at `sheet`.
    ///
    /// # Errors
    ///
    /// Returns an error when the position is not a worksheet or its records
    /// are malformed.
    pub fn features(&mut self, sheet: usize, select: FeatureSet) -> Result<Features> {
        self.ensure_ready()?;
        let (globals, layout) = self.sheet(sheet)?;
        let limits = self.base.raw_record_limits()?;
        Ok(read::read(
            &self.stream,
            &globals,
            &layout,
            sheet,
            select,
            &limits,
        )?)
    }

    /// Update the unique linear value axis of a chart. The scale fields
    /// are checked together before the ValueRange record is changed.
    ///
    /// # Errors
    ///
    /// Refuses ambiguous axes, intervals of a logarithmic axis, invalid
    /// bounds, nonpositive intervals and embedded charts without a visible
    /// host.
    pub fn set_chart_value_axis(
        &mut self,
        location: &crate::chart::Location,
        change: crate::chart::ValueAxisChange,
    ) -> Result<()> {
        self.ensure_ready()?;
        let linear = crate::chart::scale_replacement(&self.stream, location, change);
        let (at, bytes) = match linear {
            Ok(found) => found,
            Err(error) => return self.set_logarithmic_bounds(location, change, error),
        };
        if let crate::chart::Location::Embedded {
            sheet_index,
            object_id,
        } = location
        {
            self.check_chart_host(*sheet_index, *object_id, at)?;
        }
        self.operations = self.next_operation()?;
        self.stream[at..at + bytes.len()].copy_from_slice(&bytes);
        Ok(())
    }

    /// Update the bounds of the unique value axis when it is logarithmic;
    /// other changes keep the refusal of the linear scale.
    fn set_logarithmic_bounds(
        &mut self,
        location: &crate::chart::Location,
        change: crate::chart::ValueAxisChange,
        error: crate::Error,
    ) -> Result<()> {
        use crate::chart::{AxisChange, AxisKind, PlotChange};
        let (chart, details) = self.chart(location)?;
        let mut axes = chart.axes.iter().zip(&details.axes).enumerate();
        let value = axes.find(|(_, (axis, _))| axis.kind == AxisKind::ValueOrVertical);
        if let Some((i, (_, settings))) = value
            && settings.log_base.is_some()
            && change.major_unit.or(change.minor_unit).is_none()
            && !axes.any(|(_, (axis, _))| axis.kind == AxisKind::ValueOrVertical)
        {
            let bounds = AxisChange::Bounds([change.minimum, change.maximum]);
            return self.set_chart_plot(location, PlotChange::Axis(i, bounds));
        }
        Err(error.into())
    }

    /// Change an existing plain, literal title on a chart sheet or an
    /// embedded chart. Use the location from [`Package::sheet_charts`].
    /// Other chart records, including series data, stay byte-identical.
    ///
    /// # Errors
    ///
    /// Refuses missing or ambiguous charts, invisible embedded hosts,
    /// linked, rich or automatic titles, empty titles, control characters
    /// and titles longer than 255 UTF-16
    /// code units. Returns an error on malformed input or a resource limit.
    pub fn set_chart_title(
        &mut self,
        location: &crate::chart::Location,
        title: &str,
    ) -> Result<()> {
        self.set_chart_property(location, crate::chart::Property::Title(title))
    }

    /// Change one property on an existing embedded chart or chart sheet.
    ///
    /// # Errors
    ///
    /// Refuses ambiguous targets, incompatible chart families, out-of-range
    /// values and edits that cannot preserve linked text or extended styling.
    pub fn set_chart_property(
        &mut self,
        location: &crate::chart::Location,
        property: crate::chart::Property<'_>,
    ) -> Result<()> {
        self.ensure_ready()?;
        let replacement = crate::chart::replacement(&self.stream, location, property)?;
        self.apply_chart_change(location, replacement)
    }

    /// Read a chart with the changes staged so far.
    ///
    /// # Errors
    /// Refuses missing and ambiguous charts.
    pub fn chart(
        &mut self,
        location: &crate::chart::Location,
    ) -> Result<(crate::builder::Chart, crate::chart::ChartDetails)> {
        self.ensure_ready()?;
        Ok(crate::chart::staged(&self.stream, location)?)
    }

    /// Change one plot option of an existing embedded chart or chart sheet.
    ///
    /// # Errors
    /// Refuses incompatible charts, protected objects and unsupported extended styles.
    pub fn set_chart_plot(
        &mut self,
        location: &crate::chart::Location,
        change: crate::chart::PlotChange,
    ) -> Result<()> {
        self.ensure_ready()?;
        let patch = crate::chart::plot_replacement(&self.base, &self.stream, location, change)?;
        self.apply_chart_change(location, patch)
    }

    /// Change one zero-based series in an existing embedded chart or chart sheet.
    /// Returns whether any records changed.
    ///
    /// # Errors
    /// Refuses ambiguous targets, unsupported links and conflicting extended formats.
    pub fn set_chart_series(
        &mut self,
        location: &crate::chart::Location,
        index: usize,
        change: crate::chart::SeriesChange<'_>,
    ) -> Result<bool> {
        self.ensure_ready()?;
        let patch =
            crate::chart::series_replacement(&self.base, &self.stream, location, index, change)?;
        let changed = patch.is_some();
        self.apply_chart_change(location, patch)?;
        Ok(changed)
    }

    fn apply_chart_change(
        &mut self,
        location: &crate::chart::Location,
        replacement: Option<(std::ops::Range<usize>, Vec<u8>)>,
    ) -> Result<()> {
        let operations = self.next_operation()?;
        if let Some((range, bytes)) = replacement {
            if let crate::chart::Location::Embedded {
                sheet_index,
                object_id,
            } = location
            {
                self.check_chart_host(*sheet_index, *object_id, range.start)?;
            }
            stream::splice(&mut self.stream, range.start, range.end, &bytes)?;
        }
        self.operations = operations;
        Ok(())
    }

    /// Replace records `[first, end)` of the current sheet layout with
    /// `bytes`.
    fn replace(&mut self, layout: &Sheet, first: usize, end: usize, bytes: &[u8]) -> Result<()> {
        let start = layout.records[first].start;
        let stop = if end > first {
            layout.records[end - 1].end
        } else {
            start
        };
        stream::splice(&mut self.stream, start, stop, bytes)?;
        Ok(())
    }

    /// Insert `bytes` before record `at` of the current layout.
    fn insert(&mut self, layout: &Sheet, at: usize, bytes: &[u8]) -> Result<()> {
        self.replace(layout, at, at, bytes)
    }

    // -----------------------------------------------------------------------
    // Page breaks

    /// Replace the manual row breaks of `sheet`; an empty list removes them.
    /// A break whose `max` is 0 spans every column.
    ///
    /// # Errors
    ///
    /// Returns [`Error::Refused`] for more than 1,026 breaks.
    pub fn set_row_breaks(&mut self, sheet: usize, breaks: &[PageBreak]) -> Result<()> {
        self.ensure_ready()?;
        self.set_breaks(sheet, HORIZONTAL_PAGE_BREAKS, breaks, LAST_COLUMN)
    }

    /// Replace the manual column breaks of `sheet`; an empty list removes
    /// them. A break whose `max` is 0 spans every row.
    ///
    /// # Errors
    ///
    /// Returns [`Error::Refused`] for more than 1,026 breaks or a column
    /// outside the grid.
    pub fn set_column_breaks(&mut self, sheet: usize, breaks: &[PageBreak]) -> Result<()> {
        self.ensure_ready()?;
        if breaks.iter().any(|item| item.index > 255) {
            return Err(refused(
                RefusalKind::InvalidValue,
                "a column break is outside the BIFF8 grid",
            ));
        }
        self.set_breaks(sheet, VERTICAL_PAGE_BREAKS, breaks, LAST_ROW)
    }

    fn set_breaks(
        &mut self,
        sheet: usize,
        kind: u16,
        breaks: &[PageBreak],
        last: u16,
    ) -> Result<()> {
        self.step()?;
        let mut breaks: Vec<PageBreak> = breaks
            .iter()
            .map(|item| PageBreak {
                index: item.index,
                min: item.min,
                max: if item.max == 0 { last } else { item.max },
            })
            .collect();
        breaks.sort_by_key(|item| item.index);
        breaks.dedup_by_key(|item| item.index);
        if breaks
            .iter()
            .any(|item| item.min > item.max || item.index == 0)
        {
            return Err(refused(
                RefusalKind::InvalidValue,
                "a page break span is reversed or before the first cell",
            ));
        }
        let (_, layout) = self.sheet(sheet)?;
        let existing = layout.records[..layout.dimensions]
            .iter()
            .position(|record| record.kind == kind);
        let bytes = if breaks.is_empty() {
            Vec::new()
        } else {
            encode::page_breaks(kind, &breaks)
                .map_err(|_| refused(RefusalKind::InvalidValue, "too many page breaks"))?
        };
        match existing {
            Some(index) => self.replace(&layout, index, index + 1, &bytes),
            None if bytes.is_empty() => Ok(()),
            None => {
                let at = layout.breaks_insert(kind)?;
                self.insert(&layout, at, &bytes)
            },
        }
    }

    // -----------------------------------------------------------------------
    // Hyperlinks

    /// Each hyperlink of the layout: its first record and its end.
    fn hyperlink_units(layout: &Sheet) -> Vec<(usize, usize)> {
        let mut units = Vec::new();
        for (index, record) in layout.tail() {
            if record.kind == HLINK {
                let end = if layout
                    .records
                    .get(index + 1)
                    .is_some_and(|next| next.kind == HLINK_TOOLTIP)
                {
                    index + 2
                } else {
                    index + 1
                };
                units.push((index, end));
            }
        }
        units
    }

    /// Add a hyperlink after the existing ones; returns its position.
    ///
    /// # Errors
    ///
    /// Returns [`Error::Refused`] for a link without a target or a value
    /// outside its BIFF8 bound.
    pub fn add_hyperlink(&mut self, sheet: usize, link: &HyperlinkSpec) -> Result<usize> {
        self.ensure_ready()?;
        self.step()?;
        let bytes = encode::hyperlink(link)
            .map_err(|_| refused(RefusalKind::InvalidValue, "the hyperlink cannot be encoded"))?;
        let (_, layout) = self.sheet(sheet)?;
        let count = Self::hyperlink_units(&layout).len();
        let at = layout.hyperlinks_insert();
        self.insert(&layout, at, &bytes)?;
        Ok(count)
    }

    /// Replace the hyperlink at `index`.
    ///
    /// # Errors
    ///
    /// Returns [`Error::Refused`] when there is no such hyperlink.
    pub fn set_hyperlink(
        &mut self,
        sheet: usize,
        index: usize,
        link: &HyperlinkSpec,
    ) -> Result<()> {
        self.ensure_ready()?;
        self.step()?;
        let bytes = encode::hyperlink(link)
            .map_err(|_| refused(RefusalKind::InvalidValue, "the hyperlink cannot be encoded"))?;
        let (_, layout) = self.sheet(sheet)?;
        let (first, end) = *Self::hyperlink_units(&layout).get(index).ok_or(refused(
            RefusalKind::NotFound,
            "the hyperlink does not exist",
        ))?;
        self.replace(&layout, first, end, &bytes)
    }

    /// Remove the hyperlink at `index`.
    ///
    /// # Errors
    ///
    /// Returns [`Error::Refused`] when there is no such hyperlink.
    pub fn remove_hyperlink(&mut self, sheet: usize, index: usize) -> Result<()> {
        self.ensure_ready()?;
        self.step()?;
        let (_, layout) = self.sheet(sheet)?;
        let (first, end) = *Self::hyperlink_units(&layout).get(index).ok_or(refused(
            RefusalKind::NotFound,
            "the hyperlink does not exist",
        ))?;
        self.replace(&layout, first, end, &[])
    }

    // -----------------------------------------------------------------------
    // Data validations

    fn validation_records(layout: &Sheet) -> (Option<usize>, Vec<usize>) {
        let dval = layout
            .tail()
            .find(|(_, record)| record.kind == DVAL)
            .map(|(index, _)| index);
        let rules = layout
            .tail()
            .filter(|(_, record)| record.kind == DV)
            .map(|(index, _)| index)
            .collect();
        (dval, rules)
    }

    fn dval_count(&mut self, layout: &Sheet, dval: usize, count: usize) -> Result<()> {
        let record = layout.records[dval];
        let mut payload = record.payload(&self.stream).to_vec();
        if payload.len() < 18 {
            return Err(refused(
                RefusalKind::UnsupportedOperation,
                "the DVal record is malformed",
            ));
        }
        payload[14..18].copy_from_slice(&u32::try_from(count).unwrap_or(u32::MAX).to_le_bytes());
        let bytes = stream::record(DVAL, &payload)?;
        self.replace(layout, dval, dval + 1, &bytes)
    }

    /// Add a data validation after the existing ones; returns its position.
    ///
    /// # Errors
    ///
    /// Returns [`Error::Refused`] for a validation outside its BIFF8 bounds.
    pub fn add_validation(&mut self, sheet: usize, spec: &ValidationSpec) -> Result<usize> {
        self.ensure_ready()?;
        self.step()?;
        let bytes = encode::validation(spec, None).map_err(|_| {
            refused(
                RefusalKind::InvalidValue,
                "the validation cannot be encoded",
            )
        })?;
        let (_, layout) = self.sheet(sheet)?;
        let (dval, rules) = Self::validation_records(&layout);
        let position = rules.len();
        match (dval, rules.last()) {
            (Some(dval), last) => {
                let at = last.map_or(dval + 1, |last| last + 1);
                self.insert(&layout, at, &bytes)?;
                let (_, layout) = self.sheet(sheet)?;
                self.dval_count(&layout, dval, position + 1)?;
            },
            (None, _) => {
                let mut block = encode::dval(1)?;
                block.extend(bytes);
                let at = layout.validations_insert();
                self.insert(&layout, at, &block)?;
            },
        }
        Ok(position)
    }

    /// Replace the data validation at `index`.
    ///
    /// # Errors
    ///
    /// Returns [`Error::Refused`] when there is no such validation.
    pub fn set_validation(
        &mut self,
        sheet: usize,
        index: usize,
        spec: &ValidationSpec,
    ) -> Result<()> {
        self.ensure_ready()?;
        self.step()?;
        let (_, layout) = self.sheet(sheet)?;
        let (_, rules) = Self::validation_records(&layout);
        let at = *rules.get(index).ok_or(refused(
            RefusalKind::NotFound,
            "the validation does not exist",
        ))?;
        let bytes = encode::validation(spec, Some(layout.records[at].payload(&self.stream)))
            .map_err(|_| {
                refused(
                    RefusalKind::InvalidValue,
                    "the validation cannot be encoded",
                )
            })?;
        self.replace(&layout, at, at + 1, &bytes)
    }

    /// Remove the data validation at `index`; the last one takes its `DVal`
    /// with it.
    ///
    /// # Errors
    ///
    /// Returns [`Error::Refused`] when there is no such validation.
    pub fn remove_validation(&mut self, sheet: usize, index: usize) -> Result<()> {
        self.ensure_ready()?;
        self.step()?;
        let (_, layout) = self.sheet(sheet)?;
        let (dval, rules) = Self::validation_records(&layout);
        let at = *rules.get(index).ok_or(refused(
            RefusalKind::NotFound,
            "the validation does not exist",
        ))?;
        let dval = dval.ok_or(refused(
            RefusalKind::UnsupportedOperation,
            "a Dv record has no DVal",
        ))?;
        if rules.len() == 1 {
            if at != dval + 1 {
                return Err(refused(
                    RefusalKind::UnsupportedOperation,
                    "the DVal block is not contiguous",
                ));
            }
            return self.replace(&layout, dval, at + 1, &[]);
        }
        self.replace(&layout, at, at + 1, &[])?;
        let (_, layout) = self.sheet(sheet)?;
        self.dval_count(&layout, dval, rules.len() - 1)
    }

    // -----------------------------------------------------------------------
    // Conditional formats

    /// Each conditional format of the layout: its header record, its end,
    /// whether it is a `CondFmt12`, and its identifier.
    fn format_units(&self, layout: &Sheet) -> Vec<(usize, usize, bool, u16)> {
        let mut units = Vec::new();
        let records = &layout.records;
        for (index, record) in layout.tail() {
            let future = match record.kind {
                COND_FMT => false,
                COND_FMT12 => true,
                _ => continue,
            };
            let rule = if future { CF12 } else { CF };
            let mut end = index + 1;
            while records.get(end).is_some_and(|next| next.kind == rule) {
                end += 1;
            }
            let payload = record.payload(&self.stream);
            let body = if future {
                &payload[payload.len().min(12)..]
            } else {
                payload
            };
            let identifier = u16_at(body, 2) >> 1;
            units.push((index, end, future, identifier));
        }
        units
    }

    fn next_format_identifier(&self, layout: &Sheet) -> u16 {
        self.format_units(layout)
            .iter()
            .map(|unit| unit.3)
            .max()
            .map_or(1, |max| max.saturating_add(1))
    }

    /// The next free CF12/CFEx priority of the layout.
    pub(super) fn next_priority(&self, layout: &Sheet) -> u16 {
        let mut max = 0u16;
        let mut classic = 0u16;
        for (_, record) in layout.tail() {
            let payload = record.payload(&self.stream);
            match record.kind {
                CF => classic = classic.saturating_add(1),
                CF12 => {
                    if let Some(priority) = cf12_priority(payload) {
                        max = max.max(priority);
                    }
                },
                CF_EX if payload.len() >= 24 => {
                    // CFEx: frtRefHeaderU (12), fIsCF12 (4), nID (2), then
                    // CFExNonCF12 (icf, cp, icfTemplate, ipriority, …).
                    if u32_at(payload, 12) == 0 && payload.len() >= 24 {
                        max = max.max(u16_at(payload, 22));
                    }
                },
                _ => {},
            }
        }
        max.max(classic).saturating_add(1)
    }

    /// Add a conditional format with one rule after the existing ones;
    /// returns its position.
    ///
    /// # Errors
    ///
    /// Returns [`Error::Refused`] for a format outside its BIFF8 bounds.
    pub fn add_format(&mut self, sheet: usize, format: &Format) -> Result<usize> {
        self.ensure_ready()?;
        self.step()?;
        let (_, layout) = self.sheet(sheet)?;
        let identifier = self.next_format_identifier(&layout);
        let priority = self.next_priority(&layout);
        // Once an explicit priority exists, later classic rules would
        // otherwise reuse positions already occupied by CF12 rules.
        let explicit = layout.tail().any(|(_, r)| matches!(r.kind, CF12 | CF_EX));
        let bytes = format.encode(identifier, priority, explicit)?;
        let position = self.format_units(&layout).len();
        let at = layout.formats_insert();
        self.insert(&layout, at, &bytes)?;
        Ok(position)
    }

    /// Replace the conditional format at `index` with `format` (one rule);
    /// its identifier and priority are kept.
    ///
    /// # Errors
    ///
    /// Returns [`Error::Refused`] when there is no such format and
    /// [`Error::Refused`] when it holds more than one rule or a `CFEx`
    /// extends it.
    pub fn set_format(&mut self, sheet: usize, index: usize, format: &Format) -> Result<()> {
        self.ensure_ready()?;
        self.step()?;
        let (_, layout) = self.sheet(sheet)?;
        let (first, end, future, identifier) =
            *self.format_units(&layout).get(index).ok_or(refused(
                RefusalKind::NotFound,
                "the conditional format does not exist",
            ))?;
        if end - first != 2 {
            return Err(refused(
                RefusalKind::UnsupportedOperation,
                "a conditional format with several rules is replaced only as a whole",
            ));
        }
        if !future && self.extended(&layout, identifier) {
            return Err(refused(
                RefusalKind::UnsupportedOperation,
                "a conditional format a CFEx record extends is not rewritten",
            ));
        }
        let priority = if future {
            cf12_priority(layout.records[first + 1].payload(&self.stream))
                .unwrap_or_else(|| self.next_priority(&layout))
        } else {
            self.next_priority(&layout)
        };
        let bytes = format.encode(identifier, priority, future)?;
        self.replace(&layout, first, end, &bytes)
    }

    /// Change only the ranges of the conditional format at `index`; its rules
    /// keep their bytes.
    ///
    /// # Errors
    ///
    /// Returns [`Error::Refused`] when there is no such format.
    pub fn set_format_ranges(&mut self, sheet: usize, index: usize, ranges: &[Area]) -> Result<()> {
        self.ensure_ready()?;
        self.step()?;
        let (_, layout) = self.sheet(sheet)?;
        let (first, end, future, identifier) =
            *self.format_units(&layout).get(index).ok_or(refused(
                RefusalKind::NotFound,
                "the conditional format does not exist",
            ))?;
        let rules = u16::try_from(end - first - 1).unwrap_or(u16::MAX);
        let header = layout.records[first].payload(&self.stream);
        let tough = if future {
            header.get(14)
        } else {
            header.get(2)
        }
        .is_some_and(|flags| flags & 1 != 0);
        let body = encode::cond_fmt_header(ranges, rules, identifier, tough).map_err(|_| {
            refused(
                RefusalKind::InvalidValue,
                "the conditional-format ranges are invalid",
            )
        })?;
        let bytes = if future {
            let mut payload = header[..4].to_vec();
            payload.extend_from_slice(&body[4..12]);
            payload.extend(body);
            stream::record(COND_FMT12, &payload)?
        } else {
            stream::record(COND_FMT, &body)?
        };
        self.replace(&layout, first, first + 1, &bytes)
    }

    fn extended(&self, layout: &Sheet, identifier: u16) -> bool {
        layout.tail().any(|(_, record)| {
            record.kind == CF_EX && u16_at(record.payload(&self.stream), 16) == identifier
        })
    }

    /// Remove the conditional format at `index` with the `CFEx` records that
    /// extend it.
    ///
    /// # Errors
    ///
    /// Returns [`Error::Refused`] when there is no such format.
    pub fn remove_format(&mut self, sheet: usize, index: usize) -> Result<()> {
        self.ensure_ready()?;
        self.step()?;
        let (_, layout) = self.sheet(sheet)?;
        let (first, end, future, identifier) =
            *self.format_units(&layout).get(index).ok_or(refused(
                RefusalKind::NotFound,
                "the conditional format does not exist",
            ))?;
        // CFEx records of a classic format (and a CF12 that follows one) go
        // first, from the end, so the format's own indexes stay valid.
        if !future {
            let mut extensions: Vec<(usize, usize)> = Vec::new();
            for (at, record) in layout.tail() {
                if record.kind == CF_EX && u16_at(record.payload(&self.stream), 16) == identifier {
                    let is_cf12 = u32_at(record.payload(&self.stream), 12) != 0;
                    let stop = if is_cf12
                        && layout
                            .records
                            .get(at + 1)
                            .is_some_and(|next| next.kind == CF12)
                    {
                        at + 2
                    } else {
                        at + 1
                    };
                    extensions.push((at, stop));
                }
            }
            for (at, stop) in extensions.into_iter().rev() {
                let (_, layout) = self.sheet(sheet)?;
                self.replace(&layout, at, stop, &[])?;
            }
        }
        let (_, layout) = self.sheet(sheet)?;
        self.replace(&layout, first, end, &[])
    }

    // -----------------------------------------------------------------------
    // Auto-filter

    /// Set the auto-filter of `sheet` to `area`, or remove it with `None`.
    /// A new filter writes the sheet's `_FilterDatabase` name (and the
    /// internal `SupBook`/`ExternSheet` it references when the workbook has
    /// none), `AutoFilterInfo` and one drop-down object per column.
    ///
    /// # Errors
    ///
    /// Returns [`Error::Refused`] for a range outside the grid and
    /// [`Error::Refused`] for source layouts the editor does not rewrite.
    pub fn set_auto_filter(&mut self, sheet: usize, area: Option<Area>) -> Result<()> {
        self.ensure_ready()?;
        self.step()?;
        if let Some(area) = area {
            if area.last_column > 255 || area.last_column - area.first_column > 255 {
                return Err(refused(
                    RefusalKind::InvalidValue,
                    "the auto-filter range is outside the BIFF8 grid",
                ));
            }
        }
        let (globals, layout) = self.sheet(sheet)?;
        let current = layout
            .find(AUTO_FILTER_INFO)
            .map(|_| read::filter_database(&self.stream, &globals, sheet).map(|(_, area)| area));
        if current == Some(area.map(Some).unwrap_or(None)) && area.is_some() {
            return Ok(());
        }
        if let Some(Some(old)) = current
            && layout.find(FILTER_MODE).is_some()
        {
            filter::clear_rows(&mut self.stream, &layout, old);
        }
        // Drop the existing filter records and drop-down objects.
        if current.is_some() {
            self.remove_dropdowns(sheet)?;
            let (_, layout) = self.sheet(sheet)?;
            let doomed: Vec<usize> = layout
                .records
                .iter()
                .enumerate()
                .take(layout.dimensions)
                .filter(|(_, record)| {
                    matches!(
                        record.kind,
                        AUTO_FILTER_INFO
                            | AUTO_FILTER
                            | AUTO_FILTER12
                            | CONTINUE_FRT12
                            | FILTER_MODE
                    )
                })
                .map(|(index, _)| index)
                .collect();
            for index in doomed.into_iter().rev() {
                let (_, layout) = self.sheet(sheet)?;
                self.replace(&layout, index, index + 1, &[])?;
            }
        }
        let Some(area) = area else {
            return Ok(());
        };
        self.put_filter_database(sheet, area)?;
        let (_, layout) = self.sheet(sheet)?;
        let columns = area.last_column - area.first_column + 1;
        let bytes = encode::auto_filter_info(columns)?;
        self.insert(&layout, layout.dimensions, &bytes)?;
        self.add_dropdowns(sheet, area)
    }

    /// Write or update the `_FilterDatabase` name of `sheet`.
    fn put_filter_database(&mut self, sheet: usize, area: Area) -> Result<()> {
        let globals = Globals::parse(&self.stream)?;
        let xti = Self::internal_xti(&mut self.stream, sheet)?;
        let globals = if xti.1 {
            Globals::parse(&self.stream)?
        } else {
            globals
        };
        let xti = xti.0;
        let name = encode::filter_database(sheet, xti, area)?;
        if let Some((index, _)) = read::filter_database(&self.stream, &globals, sheet) {
            let record = globals.records[index];
            stream::splice(&mut self.stream, record.start, record.end, &name)?;
            return Ok(());
        }
        let at = names::append_position(&globals)?;
        stream::splice(&mut self.stream, at, at, &name)?;
        Ok(())
    }

    /// The `ExternSheet` index of the internal reference to `sheet`, added
    /// (with the internal `SupBook` and `ExternSheet`) when missing; the
    /// flag says whether the globals changed.
    fn internal_xti(stream: &mut Vec<u8>, sheet: usize) -> Result<(u16, bool)> {
        let globals = Globals::parse(stream)?;
        let sheet_u16 = u16::try_from(sheet).map_err(|_| {
            refused(
                RefusalKind::InvalidValue,
                "the sheet position exceeds 16 bits",
            )
        })?;
        let books: Vec<usize> = globals
            .records
            .iter()
            .enumerate()
            .filter(|(_, record)| record.kind == stream::SUP_BOOK)
            .map(|(index, _)| index)
            .collect();
        let internal = books
            .iter()
            .position(|index| u16_at(globals.records[*index].payload(stream), 2) == 0x0401);
        let extern_sheet = globals.first(stream::EXTERN_SHEET);
        match (internal, extern_sheet) {
            (Some(book), Some(index)) => {
                let record = globals.records[index];
                let payload = record.payload(stream);
                if globals
                    .records
                    .get(index + 1)
                    .is_some_and(|next| next.kind == stream::CONTINUE)
                {
                    return Err(refused(
                        RefusalKind::UnsupportedOperation,
                        "a continued ExternSheet is not rewritten",
                    ));
                }
                let count = usize::from(u16_at(payload, 0));
                let book = u16::try_from(book).unwrap_or(u16::MAX);
                for xti in 0..count {
                    let at = 2 + xti * 6;
                    if u16_at(payload, at) == book
                        && u16_at(payload, at + 2) == sheet_u16
                        && u16_at(payload, at + 4) == sheet_u16
                    {
                        return Ok((u16::try_from(xti).unwrap_or(u16::MAX), false));
                    }
                }
                if count >= 1_370 {
                    return Err(refused(
                        RefusalKind::UnsupportedOperation,
                        "the ExternSheet record is full",
                    ));
                }
                let mut grown = payload.to_vec();
                grown[0..2].copy_from_slice(&u16::try_from(count + 1).unwrap_or(0).to_le_bytes());
                grown.extend_from_slice(&book.to_le_bytes());
                grown.extend_from_slice(&sheet_u16.to_le_bytes());
                grown.extend_from_slice(&sheet_u16.to_le_bytes());
                let bytes = stream::record(stream::EXTERN_SHEET, &grown)?;
                stream::splice(stream, record.start, record.end, &bytes)?;
                Ok((u16::try_from(count).unwrap_or(u16::MAX), true))
            },
            (None, None) => {
                // An internal SupBook and an ExternSheet with one XTI, before
                // the first defined name or the records that follow names.
                let tabs = u16::try_from(globals.bounds.len()).unwrap_or(u16::MAX);
                let mut bytes = stream::record(
                    stream::SUP_BOOK,
                    &[tabs.to_le_bytes(), 0x0401u16.to_le_bytes()].concat(),
                )?;
                let mut xti = Vec::with_capacity(8);
                xti.extend_from_slice(&1u16.to_le_bytes());
                xti.extend_from_slice(&0u16.to_le_bytes());
                xti.extend_from_slice(&sheet_u16.to_le_bytes());
                xti.extend_from_slice(&sheet_u16.to_le_bytes());
                bytes.extend(stream::record(stream::EXTERN_SHEET, &xti)?);
                let at = names::first_link_position(&globals)?;
                stream::splice(stream, at, at, &bytes)?;
                Ok((0, true))
            },
            _ => Err(refused(
                RefusalKind::UnsupportedOperation,
                "the supporting-link records cannot represent a new internal sheet reference",
            )),
        }
    }

    // -----------------------------------------------------------------------
    // Publication

    /// Publish the staged changes.
    ///
    /// # Errors
    ///
    /// Returns an error when the edited stream cannot be written into the
    /// package or the result does not reopen.
    pub fn commit(self) -> Result<Commit> {
        let mut this = self;
        this.ensure_ready()?;
        let operations = this.operations;
        let source =
            this.source
                .take()
                .ok_or(Error::Package(crate::package::Error::InvalidData(
                    "worksheet-feature edit lost its source stream",
                )))?;
        let current_stream = this.base.workbook_stream()?;
        if current_stream.as_ref() != source.as_ref() {
            return Err(Error::PatchConflict);
        }
        if this.stream.as_slice() == this.repaired.as_deref().unwrap_or(&source)
            && this.storages.is_empty()
        {
            let bytes: Arc<[u8]> = Arc::from(this.base.to_bytes()?);
            return Ok(Commit {
                package: this.base,
                patch: Patch {
                    before: Arc::clone(&bytes),
                    after: bytes,
                },
                diagnostics: Diagnostics {
                    changed: false,
                    operations,
                },
            });
        }
        if this.base.is_signed() {
            return Err(Error::Signed);
        }
        let result = (|| -> Result<(Arc<[u8]>, Vec<u8>)> {
            let before: Arc<[u8]> = Arc::from(this.base.to_bytes()?);
            let name = workbook_stream_name(&before)?;
            let records = |error: litchi_ole_common::Error| Error::Records(error.into());
            let target = |name: &str| {
                Target::new(name.to_owned(), [name.to_owned()])
                    .map_err(|error| Error::Records(error.into()))
            };
            // A removed storage is opened as a target so the editor can
            // drop its whole subtree.
            let removed = this
                .storages
                .iter()
                .filter(|(_, change)| matches!(change, StagedStorage::Removed))
                .map(|(name, _)| target(name))
                .collect::<Result<Vec<_>>>()?;
            let targets = if removed.is_empty() {
                Targets::default()
            } else {
                Targets::new(removed).map_err(records)?
            };
            let package = ObjectPackage::open_with_options(
                before.to_vec(),
                ObjectOpenOptions::new()
                    .targets(targets)
                    .limits(ObjectLimits::default()),
            )
            .map_err(records)?;
            let mut editor = package.edit().map_err(records)?;
            let mut streams = vec![(vec![name.to_owned()], Arc::<[u8]>::from(this.stream))];
            for (storage, change) in &this.storages {
                if let StagedStorage::Native(native) = change {
                    streams.push((
                        vec![storage.clone(), super::equation::EQUATION_NATIVE.to_owned()],
                        Arc::from(native.as_slice()),
                    ));
                }
            }
            editor
                .put_streams_shared(
                    streams
                        .iter()
                        .map(|(path, data)| (path.as_slice(), Arc::clone(data))),
                )
                .map_err(records)?;
            for (storage, change) in &this.storages {
                match change {
                    StagedStorage::New { kind, native } => {
                        let file = objects::storage_file(*kind, native)?;
                        editor
                            .add_storage(target(storage)?, file)
                            .map_err(records)?;
                    },
                    StagedStorage::File(file) => {
                        editor
                            .add_storage(target(storage)?, file.clone())
                            .map_err(records)?;
                    },
                    StagedStorage::Removed => {
                        editor.remove_storage(storage).map_err(records)?;
                    },
                    StagedStorage::Native(_) => {},
                }
            }
            if let Some(id) = this.removed_cache {
                editor
                    .remove_stream(&["_SX_DB_CUR".into(), format!("{id:04X}")])
                    .map_err(records)?
                    .ok_or(Error::PatchConflict)?;
            }
            let committed = editor
                .commit()
                .map_err(|error| Error::Records(error.into()))?;
            let rendered = committed.package().source_shared().as_ref().clone();
            Ok((before, rendered))
        })();
        // Rendering or candidate construction can fail after the leading
        // source check. Prefer a concurrent source change over that error;
        // successful publication is fenced again by `republish` below.
        this.base.ensure_source_fence()?;
        let (before, rendered) = result?;
        let after: Arc<[u8]> = Arc::from(rendered.as_slice());
        let package = crate::package::republish(&this.base, rendered)?;
        Ok(Commit {
            package,
            patch: Patch { before, after },
            diagnostics: Diagnostics {
                changed: true,
                operations,
            },
        })
    }
}

fn workbook_stream_name(bytes: &[u8]) -> Result<&'static str> {
    let ole = litchi_cfb::OleFile::open(
        std::io::Cursor::new(bytes),
        litchi_cfb::OleFileLimits::default(),
    )
    .map_err(|error| Error::Records(crate::Error::Cfb(error)))?;
    Ok(if ole.exists(&["Workbook"]) {
        "Workbook"
    } else {
        "Book"
    })
}

fn cf12_priority(payload: &[u8]) -> Option<u16> {
    // Walk the CF12 layout to `ipriority`.
    let cce1 = usize::from(u16_at(payload, 14));
    let cce2 = usize::from(u16_at(payload, 16));
    let cb = u32_at(payload, 18) as usize;
    let mut at = 22 + if cb == 0 { 2 } else { cb };
    at += cce1 + cce2;
    let active = usize::from(u16_at(payload, at));
    at += 2 + active + 1;
    (at + 2 <= payload.len()).then(|| u16_at(payload, at))
}

/// Compile a conditional-format or validation formula (text without a
/// leading `=`) into BIFF8 tokens: same-sheet references, numbers, strings,
/// operators and the built-in worksheet functions (not `CALL`,
/// `REGISTER.ID` or `EXEC`; add-in functions such as `ISODD` are not
/// built-in in BIFF8).
///
/// # Errors
///
/// Returns [`Error::Refused`] for a formula the tokenizer cannot encode.
pub fn compile_formula(formula: &str) -> Result<Vec<u8>> {
    compile_formula_with_origin(formula, None)
}

/// Compile a worksheet rule's formula using its first target range as the
/// origin of relative references.
///
/// # Errors
///
/// Returns a typed refusal for an invalid range or an unsupported formula.
pub fn compile_rule_formula(formula: &str, first_range: Area) -> Result<Vec<u8>> {
    if first_range.first_row > first_range.last_row
        || first_range.first_column > first_range.last_column
        || first_range.last_column > 255
    {
        return Err(refused(
            RefusalKind::InvalidValue,
            "the rule needs an ordered BIFF8 target range",
        ));
    }
    compile_formula_with_origin(
        formula,
        Some((
            first_range.first_row.into(),
            first_range.first_column.into(),
        )),
    )
}

fn compile_formula_with_origin(formula: &str, origin: Option<(u32, u32)>) -> Result<Vec<u8>> {
    let tokens = crate::writer::FormulaTokenizer::extended()
        .tokenize(formula)
        .map_err(|_| {
            refused(
                RefusalKind::InvalidValue,
                "the formula cannot be encoded as BIFF8 tokens",
            )
        })?;
    crate::writer::formula::encode_ptg_tokens_by_arity(&tokens, origin).map_err(|_| {
        refused(
            RefusalKind::InvalidValue,
            "the formula cannot be encoded as BIFF8 tokens",
        )
    })
}

#[cfg(test)]
mod tests {
    use super::{Edit, Error};
    use crate::{Builder, SourceBackedError, SourceBackedWorkbook};
    use litchi_core::{ReadAt, SourceVersion};
    use std::io;
    use std::sync::Arc;
    use std::sync::atomic::{AtomicU64, AtomicUsize, Ordering};

    struct SourceHook {
        bytes: Arc<[u8]>,
        observations: AtomicUsize,
        revision: AtomicU64,
        bump_at: AtomicUsize,
    }

    impl SourceHook {
        fn new(bytes: Vec<u8>) -> Self {
            Self {
                bytes: Arc::from(bytes),
                observations: AtomicUsize::new(0),
                revision: AtomicU64::new(0),
                bump_at: AtomicUsize::new(0),
            }
        }

        fn bump_after_versions(&self, additional: usize) {
            self.bump_at.store(
                self.observations
                    .load(Ordering::SeqCst)
                    .saturating_add(additional),
                Ordering::SeqCst,
            );
        }
    }

    impl ReadAt for SourceHook {
        fn len(&self) -> io::Result<u64> {
            u64::try_from(self.bytes.len())
                .map_err(|_| io::Error::other("source length does not fit u64"))
        }

        fn read_at(&self, offset: u64, output: &mut [u8]) -> io::Result<usize> {
            let start = usize::try_from(offset)
                .map_err(|_| io::Error::new(io::ErrorKind::InvalidInput, "offset overflow"))?;
            if start >= self.bytes.len() || output.is_empty() {
                return Ok(0);
            }
            let count = output.len().min(self.bytes.len() - start);
            output[..count].copy_from_slice(&self.bytes[start..start + count]);
            Ok(count)
        }

        fn version(&self) -> io::Result<SourceVersion> {
            let ordinal = self.observations.fetch_add(1, Ordering::SeqCst) + 1;
            let observed =
                SourceVersion::new(0x584c_535f_4645_4154, self.revision.load(Ordering::SeqCst));
            if self.bump_at.load(Ordering::SeqCst) == ordinal {
                self.bump_at.store(0, Ordering::SeqCst);
                self.revision.fetch_add(1, Ordering::SeqCst);
            }
            Ok(observed)
        }
    }

    fn source_bytes() -> Vec<u8> {
        let mut builder = Builder::new();
        let sheet = builder.add_worksheet("Sheet1").unwrap();
        builder.write_number(sheet, 0, 0, 1.0).unwrap();
        builder.build().unwrap().to_bytes().unwrap()
    }

    fn oversized_edit(source: &Arc<SourceHook>) -> Edit {
        let reader: Arc<dyn ReadAt> = source.clone();
        let workbook = SourceBackedWorkbook::from_read_at(reader).unwrap();
        let package = crate::Package::from_source(workbook).unwrap();
        let mut edit = Edit::new(&package).unwrap();
        edit.ensure_ready().unwrap();
        edit.stream = vec![0; 128 * 1024 * 1024 + 1];
        edit
    }

    #[test]
    fn package_edit_entry_keeps_workbook_stream_cold() {
        let package = Builder::new().build().unwrap();
        let edit = Edit::new(&package).unwrap();
        assert!(edit.source.is_none());
        assert!(edit.stream.is_empty());
    }

    #[test]
    fn empty_note_author_is_rejected_before_publication() {
        let package = Builder::new().build().unwrap();
        let mut edit = package.edit_sheet_features().unwrap();
        assert!(edit.add_note(0, 0, 0, "", "text").is_err());
        assert!(edit.add_note(0, 0, 0, "Author", "text").is_ok());
        let package = edit.commit().unwrap().into_package();
        let bytes = package.to_bytes().unwrap();
        assert!(crate::Package::from_bytes(&bytes).is_ok());
    }

    #[test]
    fn render_error_keeps_the_stable_admission_limit() {
        let source = Arc::new(SourceHook::new(source_bytes()));
        let edit = oversized_edit(&source);

        assert!(matches!(
            edit.commit(),
            Err(Error::Records(crate::Error::Object(
                litchi_ole_common::Error::Limit {
                    kind: litchi_ole_common::LimitKind::StreamBytes,
                    ..
                }
            )))
        ));
    }

    #[test]
    fn render_error_prefers_a_source_change_seen_after_the_leading_fence() {
        let source = Arc::new(SourceHook::new(source_bytes()));
        let edit = oversized_edit(&source);
        // Object-package admission rejects a stream over its finite limit.
        // The hook bumps immediately after `before`'s last source observation,
        // leaving that admission error to the trailing owner fence.
        source.bump_after_versions(5);

        assert!(matches!(
            edit.commit(),
            Err(Error::Package(crate::package::Error::Source(
                SourceBackedError::SourceChanged { .. }
            )))
        ));
    }
}

/// Apply a patch to the exact package it was made from.
pub(super) fn apply(package: &Package, patch: &Patch) -> Result<Commit> {
    let bytes = package.to_bytes().map_err(crate::scoped::package_error)?;
    if bytes.as_slice() != patch.before() {
        return Err(Error::PatchConflict);
    }
    if patch.is_noop() {
        return Ok(Commit {
            package: package.clone(),
            patch: patch.clone(),
            diagnostics: Diagnostics {
                changed: false,
                operations: 0,
            },
        });
    }
    if package.is_signed() {
        return Err(Error::Signed);
    }
    Ok(Commit {
        package: crate::package::republish(package, patch.after().to_vec())?,
        patch: patch.clone(),
        diagnostics: Diagnostics {
            changed: true,
            operations: 0,
        },
    })
}

/// One conditional format with one rule.
#[derive(Debug, Clone, PartialEq)]
pub struct Format {
    /// The ranges it applies to.
    pub ranges: Vec<Area>,
    /// The rule.
    pub rule: FormatRule,
    /// The formatting.
    pub style: StyleSpec,
    /// `fStopIfTrue` (Office 2007 rules only).
    pub stop_if_true: bool,
}

/// The rule of a [`Format`]. Formulas are BIFF8 token streams.
#[derive(Debug, Clone, PartialEq)]
pub enum FormatRule {
    /// A classic cell-value comparison (`cp` 1–8).
    CellIs {
        /// `cp`.
        operator: u8,
        /// The operands.
        formulas: [Vec<u8>; 2],
    },
    /// A classic formula rule.
    Expression(Vec<u8>),
    /// An Office 2007 rule with a template (`icfTemplate`), its parameters
    /// and, for a formula template, its formula.
    Template {
        /// `icfTemplate`.
        template: u16,
        /// `rgbTemplateParms`.
        params: [u8; 16],
        /// The formula of the template.
        formula: Vec<u8>,
    },
    /// A top/bottom N filter (`ct` 5).
    TopN {
        /// Top (not bottom).
        top: bool,
        /// A percentage.
        percent: bool,
        /// The rank.
        rank: u16,
    },
    /// A color scale: thresholds (`cfvoType`, number, formula) and colors.
    ColorScale(Vec<(Threshold, u32)>),
    /// A data bar.
    DataBar {
        /// The bar color.
        color: u32,
        /// The minimum.
        min: Threshold,
        /// The maximum.
        max: Threshold,
        /// `iPercentMin`.
        min_length: u8,
        /// `iPercentMax`.
        max_length: u8,
        /// `fShowValue`.
        show_value: bool,
    },
    /// An icon set.
    IconSet {
        /// `iIconSet`.
        set: u8,
        /// The thresholds after the first icon.
        thresholds: Vec<Threshold>,
        /// `fReverse`.
        reverse: bool,
        /// Whether the value is shown.
        show_value: bool,
    },
    /// An icon set that names the comparison of each threshold.
    ComparedIconSet {
        /// `iIconSet`.
        set: u8,
        /// The thresholds, each with `fEqual` (greater than or equal).
        thresholds: Vec<(Threshold, bool)>,
        /// `fReverse`.
        reverse: bool,
        /// Whether the value is shown.
        show_value: bool,
    },
}

/// A threshold to encode: `cfvoType` with a number or formula tokens.
#[derive(Debug, Clone, PartialEq)]
pub struct Threshold {
    /// `cfvoType`.
    pub kind: u8,
    /// The number.
    pub number: Option<f64>,
    /// The formula tokens.
    pub formula: Option<Vec<u8>>,
}

impl Threshold {
    fn encode(&self, out: &mut Vec<u8>) -> Result<()> {
        let formula = match (self.kind, self.formula.as_deref()) {
            (7, Some(tokens)) => {
                Some(crate::formula::cfvo_value_formula(tokens).ok_or_else(|| {
                    refused(
                        RefusalKind::InvalidValue,
                        "a visual threshold needs an absolute scalar formula on the same sheet",
                    )
                })?)
            },
            (7, None) | (_, Some(_)) => {
                return Err(refused(
                    RefusalKind::InvalidValue,
                    "visual threshold kind and formula disagree",
                ));
            },
            (_, None) => None,
        };
        encode::cfvo(out, self.kind, self.number, formula.as_deref());
        Ok(())
    }
}

/// The visual part of an Office 2007 icon-set rule. Each threshold carries
/// `fEqual`, whether the bound itself belongs to its icon.
fn icon_set(
    rule: &mut Rule12,
    (set, reverse, show_value): (u8, bool, bool),
    thresholds: &mut dyn ExactSizeIterator<Item = (&Threshold, bool)>,
) -> Result<()> {
    rule.ct = 6;
    rule.template = 4;
    rule.style = StyleSpec::default();
    rule.stop_if_true = false;
    let count = u8::try_from(thresholds.len()).unwrap_or(0);
    let flags = u8::from(!show_value) | (u8::from(reverse) << 2);
    rule.payload
        .extend_from_slice(&[0, 0, 0, count, set, flags]);
    for (threshold, equal) in thresholds {
        threshold.encode(&mut rule.payload)?;
        rule.payload.push(u8::from(equal));
        rule.payload.extend_from_slice(&[0; 4]);
    }
    Ok(())
}

impl Format {
    fn encode(&self, identifier: u16, priority: u16, explicit: bool) -> Result<Vec<u8>> {
        let invalid = |_| {
            refused(
                RefusalKind::InvalidValue,
                "the conditional format cannot be encoded",
            )
        };
        match &self.rule {
            FormatRule::CellIs { operator, formulas } if !self.stop_if_true && !explicit => {
                encode::classic_format(
                    &self.ranges,
                    identifier,
                    1,
                    *operator,
                    [&formulas[0], &formulas[1]],
                    &self.style,
                )
                .map_err(invalid)
            },
            FormatRule::Expression(formula) if !self.stop_if_true && !explicit => {
                encode::classic_format(&self.ranges, identifier, 2, 0, [formula, &[]], &self.style)
                    .map_err(invalid)
            },
            rule => {
                let mut cf12 = Rule12 {
                    ct: 2,
                    cp: 0,
                    formulas: [Vec::new(), Vec::new()],
                    style: self.style.clone(),
                    stop_if_true: self.stop_if_true,
                    priority,
                    template: 1,
                    params: [0; 16],
                    payload: Vec::new(),
                };
                match rule {
                    FormatRule::CellIs { operator, formulas } => {
                        cf12.ct = 1;
                        cf12.cp = *operator;
                        cf12.template = 0;
                        cf12.formulas = formulas.clone();
                    },
                    FormatRule::Expression(formula) => cf12.formulas[0] = formula.clone(),
                    FormatRule::Template {
                        template,
                        params,
                        formula,
                    } => {
                        cf12.template = *template;
                        cf12.params = *params;
                        cf12.formulas[0] = formula.clone();
                    },
                    FormatRule::TopN { top, percent, rank } => {
                        cf12.ct = 5;
                        cf12.template = 5;
                        let flags = u8::from(*top) | (u8::from(*percent) << 1);
                        cf12.params[0] = flags;
                        cf12.params[1..3].copy_from_slice(&rank.to_le_bytes());
                        cf12.payload.extend_from_slice(&4u16.to_le_bytes());
                        cf12.payload.push(0);
                        cf12.payload.push(flags);
                        cf12.payload.extend_from_slice(&rank.to_le_bytes());
                    },
                    FormatRule::ColorScale(points) => {
                        if !(2..=3).contains(&points.len()) {
                            return Err(refused(
                                RefusalKind::InvalidValue,
                                "a color scale has two or three points",
                            ));
                        }
                        cf12.ct = 3;
                        cf12.template = 2;
                        cf12.style = StyleSpec::default();
                        cf12.stop_if_true = false;
                        let count = points.len() as u8;
                        cf12.payload
                            .extend_from_slice(&[0, 0, 0, count, count, 0x03]);
                        let domain = |index: usize| -> f64 {
                            match (index, points.len()) {
                                (0, _) => 0.0,
                                (1, 3) => 0.5,
                                _ => 1.0,
                            }
                        };
                        for (index, (threshold, _)) in points.iter().enumerate() {
                            threshold.encode(&mut cf12.payload)?;
                            cf12.payload.extend_from_slice(&domain(index).to_le_bytes());
                        }
                        for (index, (_, color)) in points.iter().enumerate() {
                            cf12.payload.extend_from_slice(&domain(index).to_le_bytes());
                            encode::cf_color(&mut cf12.payload, *color);
                        }
                    },
                    FormatRule::DataBar {
                        color,
                        min,
                        max,
                        min_length,
                        max_length,
                        show_value,
                    } => {
                        if min_length >= max_length || *max_length > 100 {
                            return Err(refused(
                                RefusalKind::InvalidValue,
                                "a data bar's lengths must rise to at most 100",
                            ));
                        }
                        cf12.ct = 4;
                        cf12.template = 3;
                        cf12.style = StyleSpec::default();
                        cf12.stop_if_true = false;
                        cf12.payload.extend_from_slice(&[
                            0,
                            0,
                            0,
                            u8::from(!*show_value) << 1,
                            *min_length,
                            *max_length,
                        ]);
                        encode::cf_color(&mut cf12.payload, *color);
                        min.encode(&mut cf12.payload)?;
                        max.encode(&mut cf12.payload)?;
                    },
                    FormatRule::IconSet {
                        set,
                        thresholds,
                        reverse,
                        show_value,
                    } => icon_set(
                        &mut cf12,
                        (*set, *reverse, *show_value),
                        &mut thresholds.iter().map(|threshold| (threshold, true)),
                    )?,
                    FormatRule::ComparedIconSet {
                        set,
                        thresholds,
                        reverse,
                        show_value,
                    } => icon_set(
                        &mut cf12,
                        (*set, *reverse, *show_value),
                        &mut thresholds
                            .iter()
                            .map(|(threshold, equal)| (threshold, *equal)),
                    )?,
                }
                encode::future_format(&self.ranges, identifier, &cf12).map_err(invalid)
            },
        }
    }
}
