//! Workbook/container hosting and transactional chart edits.

mod graph;
pub use graph::Graph;
mod property;
pub use property::Property;
pub(crate) use property::replacement;
pub(super) mod series;
pub(crate) use series::series_replacement;
pub use series::{SeriesChange, SeriesDetails};
mod scale;
pub use scale::ValueAxisChange;
pub(crate) use scale::scale_replacement;
mod title;

use litchi_core::edit::RefusalKind;
#[cfg(test)]
use std::collections::HashMap;
use std::collections::HashSet;
use std::sync::Arc;

use litchi_biff::{Limits as BiffLimits, Records};
use litchi_ograph::chart::{Kind as GraphChartKind, Ref as GraphChartRef};
use litchi_ole_common::object::{
    Edit as ObjectEditor, Limits as ObjectLimits, OpenOptions, Package as ObjectPackage, Targets,
};

use super::chart_area;
#[cfg(test)]
use super::codec::serialize_chart;
use super::codec::{parse_with_details, patch_chart_data};
use super::model::{CacheKind, Chart, Formula, Limits, Location, Role, Selector, Value};
use super::wire::EOF;
use super::wire::{
    BOF, BOUNDSHEET, CHART, EXTERN_SHEET, LBL, OBJ, RR_TAB_ID, SUP_BOOK, WINDOW1,
    chart_scan_limits, graph_error, invalid, invalid_error, parse_biff8_string, record, u16_at,
    u32_at, validate_limits,
};
use crate::{Error, Result};

/// Chart plus its current workbook host location.
#[derive(Clone, Debug, PartialEq)]
pub struct Entry {
    /// Stable location within the current workbook revision.
    pub location: Location,
    /// Owned chart model.
    pub chart: Chart,
}

#[derive(Clone)]
struct StoredChart {
    repairs: crate::ToleranceReport,
    entry: Entry,
    details: super::ChartDetails,
    start: usize,
    end: usize,
    #[cfg(test)]
    object: Option<(usize, usize)>,
}

fn remember_repairs(package: &crate::Package, charts: &[StoredChart]) {
    let mut sheets = std::collections::BTreeMap::<usize, crate::ToleranceReport>::new();
    for chart in charts.iter().filter(|chart| !chart.repairs.is_clean()) {
        sheets
            .entry(chart.entry.location.sheet_index())
            .or_default()
            .absorb(chart.repairs.clone());
    }
    for (sheet, report) in sheets {
        package.record_chart_repairs(sheet, report);
    }
}

const UNSUPPORTED_AUTHORING_REASON: &str = "fresh and replacement XLS chart authoring requires the complete Office-compatible BIFF chart grammar";
const UNSUPPORTED_EMBEDDED_MUTATION_REASON: &str = "embedded XLS chart mutation requires complete MsoDrawing/Continue, Obj/Continue, chart-substream, and OfficeArt drawing-group ownership";

pub(crate) fn unsupported_authoring<T>() -> Result<T> {
    Err(
        litchi_ograph::Error::Refused(litchi_core::edit::Refusal::new(
            RefusalKind::UnsupportedContent,
            "author",
            UNSUPPORTED_AUTHORING_REASON,
        ))
        .into(),
    )
}

pub(crate) fn unsupported_embedded_mutation<T>() -> Result<T> {
    Err(
        litchi_ograph::Error::Refused(litchi_core::edit::Refusal::new(
            RefusalKind::UnsupportedOperation,
            "embedded XLS chart drawing",
            UNSUPPORTED_EMBEDDED_MUTATION_REASON,
        ))
        .into(),
    )
}

/// A staged edit of the BIFF8 chart substreams of one package (the `chart`
/// family): `Package::edit_charts` starts it, [`Edit::commit`] publishes a
/// new package. Dropping it discards it.
pub struct Edit {
    base: crate::scoped::Base,
    pub(super) package: Option<ObjectEditor>,
    pub(super) workbook_path: Vec<String>,
    pub(super) workbook: Arc<[u8]>,
    limits: Limits,
    charts: Vec<StoredChart>,
}

impl Edit {
    /// Takes ownership of an XLS compound file and validates its chart inventory.
    /// # Errors
    ///
    /// Returns an error if validation, decoding, encoding, or the requested operation fails.
    #[cfg(test)]
    pub(crate) fn open(bytes: Vec<u8>, limits: Limits) -> Result<Self> {
        Self::open_based(None, bytes, limits)
    }

    fn open_based(base: crate::scoped::Base, bytes: Vec<u8>, limits: Limits) -> Result<Self> {
        validate_limits(limits)?;
        let package = ObjectPackage::open_with_options(
            bytes,
            OpenOptions::new()
                .targets(Targets::default())
                .limits(ObjectLimits::default()),
        )?
        .edit()?;
        let workbook_path = [vec!["Workbook".into()], vec!["Book".into()]]
            .into_iter()
            .find(|path| package.stream(path).is_some())
            .ok_or_else(|| Error::InvalidData("Workbook stream not found".into()))?;
        let workbook = package
            .stream_shared(&workbook_path)
            .ok_or_else(|| Error::InvalidData("selected Workbook stream disappeared".into()))?;
        if workbook.len() > limits.max_workbook_bytes {
            return invalid(CHART, "Workbook stream exceeds chart editor limit");
        }
        let charts = parse_workbook_charts(&workbook, limits, None, false)?;
        if let Some(package) = &base {
            remember_repairs(package, &charts);
        }
        Ok(Self {
            base,
            package: Some(package),
            workbook_path,
            workbook,
            limits,
            charts,
        })
    }

    fn lazy(package: &crate::Package, limits: Limits) -> Result<Self> {
        validate_limits(limits)?;
        if package.is_encrypted() {
            return Err(Error::refused(
                RefusalKind::Protected,
                "edit chart",
                "an encrypted workbook cannot be republished by a scoped edit",
            ));
        }
        Ok(Self {
            base: Some(package.clone()),
            package: None,
            workbook_path: Vec::new(),
            workbook: Arc::new([]),
            limits,
            charts: Vec::new(),
        })
    }

    fn ensure_open(&mut self) -> Result<()> {
        if self.package.is_none() {
            let source = self
                .base
                .as_ref()
                .ok_or(Error::Internal("missing chart source"))?;
            let (base, bytes) = crate::scoped::capture(source)?;
            *self = Self::open_based(base, bytes, self.limits)?;
        }
        Ok(())
    }

    // Inventory reads only need the BIFF stream. Capture the editable compound
    // file on the first mutation or commit. Source-backed and signed packages
    // retain their original version and admission checks at first access.
    fn ensure_inventory(&mut self) -> Result<()> {
        if !self.workbook.is_empty() {
            return Ok(());
        }
        let source = self
            .base
            .as_ref()
            .ok_or(Error::Internal("missing chart source"))?;
        if source.is_source_backed() || source.is_signed() {
            return self.ensure_open();
        }
        let workbook = source
            .workbook_stream()
            .map_err(crate::scoped::package_error)?;
        if workbook.len() > self.limits.max_workbook_bytes {
            return invalid(CHART, "Workbook stream exceeds chart editor limit");
        }
        let charts = parse_workbook_charts(&workbook, self.limits, None, false)?;
        remember_repairs(source, &charts);
        self.workbook = workbook;
        self.charts = charts;
        Ok(())
    }

    /// Iterates borrowed chart entries in workbook drawing order.
    #[must_use]
    pub fn charts(&mut self) -> Result<impl ExactSizeIterator<Item = &Entry>> {
        self.ensure_inventory()?;
        Ok(self.charts.iter().map(|value| &value.entry))
    }

    /// Validates the known MS-XLS chart semantics in every discovered chart.
    ///
    /// This read-only pass does not evaluate formulas, inspect a renderer, or
    /// rewrite the `OfficeArt` drawing graph that hosts embedded charts. The
    /// ordinary [`crate::Package::edit_charts`] path remains compatible with partial chart
    /// projections; callers opt into this stricter data-relationship check.
    ///
    /// # Errors
    ///
    /// Returns the first semantic validation error found in the discovered
    /// chart entries.
    pub fn validate_semantics(&mut self) -> Result<()> {
        self.ensure_inventory()?;
        for value in &self.charts {
            value.entry.chart.validate_semantics(self.limits)?;
        }
        Ok(())
    }

    /// Updates one existing series formula on a chart sheet.
    ///
    /// The operation patches only the target `BRAI` record and preserves the
    /// original chart stream allocation, including unknown records. Embedded
    /// chart edits remain refused because their worksheet `OfficeArt` graph is
    /// not owned by this data-only editor.
    /// # Errors
    ///
    /// Returns an error if validation, decoding, encoding, or the requested operation fails.
    pub fn set_formula(
        &mut self,
        selector: Selector<'_>,
        series: usize,
        role: Role,
        formula: Formula,
    ) -> Result<()> {
        let location = self
            .resolve(selector)?
            .ok_or_else(|| invalid_error(CHART, "chart selector was not found"))?;
        let index = self
            .charts
            .iter()
            .position(|value| value.entry.location == location)
            .ok_or_else(|| invalid_error(CHART, "chart location was not found"))?;
        let stored = self
            .charts
            .get(index)
            .ok_or_else(|| invalid_error(CHART, "chart inventory index is invalid"))?;
        if !matches!(&location, Location::ChartSheet { .. }) {
            return unsupported_embedded_mutation();
        }
        let mut updated = stored.entry.chart.clone();
        updated.set_formula_with(series, role, formula, self.limits)?;
        let source = self
            .workbook
            .get(stored.start..stored.end)
            .ok_or_else(|| invalid_error(CHART, "chart source range is invalid"))?;
        let patched = patch_chart_data(source, &stored.entry.chart, &updated, self.limits)?;
        let workbook = replace_chart_sheet_stream(
            &self.workbook,
            location.sheet_index(),
            stored.start,
            stored.end,
            &patched,
            self.limits,
        )?;
        self.install_workbook(workbook).map(drop)
    }

    /// Updates one existing chart cache cell without changing its section or
    /// coordinate. Embedded chart edits remain refused atomically.
    /// # Errors
    ///
    /// Returns an error if validation, decoding, encoding, or the requested operation fails.
    pub fn set_cache(
        &mut self,
        selector: Selector<'_>,
        kind: CacheKind,
        series: u8,
        point: u16,
        format: u16,
        value: Value,
    ) -> Result<()> {
        let location = self
            .resolve(selector)?
            .ok_or_else(|| invalid_error(CHART, "chart selector was not found"))?;
        let index = self
            .charts
            .iter()
            .position(|value| value.entry.location == location)
            .ok_or_else(|| invalid_error(CHART, "chart location was not found"))?;
        let stored = self
            .charts
            .get(index)
            .ok_or_else(|| invalid_error(CHART, "chart inventory index is invalid"))?;
        if !matches!(&location, Location::ChartSheet { .. }) {
            return unsupported_embedded_mutation();
        }
        let mut updated = stored.entry.chart.clone();
        updated.set_cache_with(kind, series, point, format, value, self.limits)?;
        let source = self
            .workbook
            .get(stored.start..stored.end)
            .ok_or_else(|| invalid_error(CHART, "chart source range is invalid"))?;
        let patched = patch_chart_data(source, &stored.entry.chart, &updated, self.limits)?;
        let workbook = replace_chart_sheet_stream(
            &self.workbook,
            location.sheet_index(),
            stored.start,
            stored.end,
            &patched,
            self.limits,
        )?;
        self.install_workbook(workbook).map(drop)
    }

    /// Replaces only the fixed chart-area geometry of one existing chart.
    ///
    /// The BIFF `Chart` record remains the same length and at the same offset;
    /// unknown records, formulas, caches, and the worksheet `OfficeArt` object
    /// are not reconstructed. For an embedded chart this changes only the
    /// inert chart-substream geometry; it does not resize or move the host
    /// object.
    /// # Errors
    ///
    /// Returns an error if validation, decoding, encoding, or the requested operation fails.
    pub fn set_chart_area(&mut self, selector: Selector<'_>, rect: chart_area::Rect) -> Result<()> {
        let location = self
            .resolve(selector)?
            .ok_or_else(|| invalid_error(CHART, "chart selector was not found"))?;
        let index = self
            .charts
            .iter()
            .position(|value| value.entry.location == location)
            .ok_or_else(|| invalid_error(CHART, "chart location was not found"))?;
        let stored = self
            .charts
            .get(index)
            .ok_or_else(|| invalid_error(CHART, "chart inventory index is invalid"))?;
        let mut transaction = stored.entry.chart.edit_chart_area()?;
        transaction.set_rect(rect)?;
        let commit = transaction.commit()?;
        let Some(change) = commit.patch().change() else {
            return Ok(());
        };
        let source = self
            .workbook
            .get(stored.start..stored.end)
            .ok_or_else(|| invalid_error(CHART, "chart source range is invalid"))?;
        let patched = chart_area::patch(source, change, self.limits)?;
        let workbook = patch_chart_stream(
            &self.workbook,
            stored.start,
            stored.end,
            &patched,
            self.limits,
        )?;
        self.install_workbook(workbook).map(drop)
    }

    /// Consume the editor and return the parsed chart inventory without persisting.
    #[must_use]
    pub fn into_charts(mut self) -> Result<Vec<Entry>> {
        self.ensure_inventory()?;
        Ok(self.charts.into_iter().map(|value| value.entry).collect())
    }

    /// Looks up a chart by worksheet name and semantic position.
    /// # Errors
    ///
    /// Returns an error if validation, decoding, encoding, or the requested operation fails.
    pub fn get(&mut self, selector: Selector<'_>) -> Result<Option<&Chart>> {
        let Some(location) = self.resolve(selector)? else {
            return Ok(None);
        };
        self.at(&location)
    }

    /// Looks up a chart using a checked low-level host location.
    ///
    /// # Errors
    ///
    /// Returns an error if the deferred chart inventory cannot be opened.
    pub fn at(&mut self, location: &Location) -> Result<Option<&Chart>> {
        self.ensure_inventory()?;
        Ok(self
            .charts
            .iter()
            .find(|value| &value.entry.location == location)
            .map(|value| &value.entry.chart))
    }

    /// Refuses fresh embedded-chart authoring until its complete BIFF grammar is available.
    ///
    /// The editor is unchanged when this returns
    /// [`litchi_ograph::Error::Refused`] through [`Error::Graph`].
    /// # Errors
    ///
    /// Returns an error if validation, decoding, encoding, or the requested operation fails.
    pub fn add(&mut self, _sheet: &str, _chart: Chart) -> Result<Location> {
        unsupported_authoring()
    }

    /// Refuses fresh embedded-chart authoring at a checked raw host location.
    ///
    /// The editor is unchanged when this returns
    /// [`litchi_ograph::Error::Refused`] through [`Error::Graph`].
    /// # Errors
    ///
    /// Returns an error if validation, decoding, encoding, or the requested operation fails.
    pub fn insert_at(
        &mut self,
        _sheet_index: usize,
        _object_id: u16,
        _index: usize,
        _chart: Chart,
    ) -> Result<()> {
        unsupported_authoring()
    }

    #[cfg(test)]
    pub(crate) fn insert_fixture_at(
        &mut self,
        sheet_index: usize,
        object_id: u16,
        index: usize,
        chart: Chart,
    ) -> Result<()> {
        self.ensure_open()?;
        let (_, sheets) = bindings(&self.workbook)?;
        let sheet = sheets
            .iter()
            .find(|value| value.index == sheet_index)
            .ok_or_else(|| invalid_error(BOUNDSHEET, "worksheet index was not found"))?;
        if sheet.kind != 0 {
            return invalid(BOUNDSHEET, "embedded charts require a worksheet tab");
        }
        if object_id == 0 || sheet_object_ids(&self.workbook, sheet)?.contains(&object_id) {
            return invalid(OBJ, "embedded chart object ID is zero or duplicated");
        }
        chart.validate(self.limits)?;
        let original = self.charts.clone();
        let mut desired = original.iter().map(|v| v.entry.clone()).collect::<Vec<_>>();
        let positions = desired
            .iter()
            .enumerate()
            .filter_map(|(i, value)| (value.location.sheet_index() == sheet_index).then_some(i))
            .collect::<Vec<_>>();
        if index > positions.len() {
            return invalid(CHART, "embedded chart insertion index is out of range");
        }
        let insert = positions
            .get(index)
            .copied()
            .unwrap_or_else(|| positions.last().map_or(desired.len(), |v| v + 1));
        desired.insert(
            insert,
            Entry {
                location: Location::Embedded {
                    sheet_index,
                    object_id,
                },
                chart,
            },
        );
        self.commit_fixture(&original, desired)
    }

    /// Refuses fresh chart-sheet authoring until its complete BIFF grammar is available.
    ///
    /// The editor is unchanged when this returns
    /// [`litchi_ograph::Error::Refused`] through [`Error::Graph`].
    /// # Errors
    ///
    /// Returns an error if validation, decoding, encoding, or the requested operation fails.
    pub fn add_sheet(&mut self, _name: impl Into<String>, _chart: Chart) -> Result<()> {
        unsupported_authoring()
    }

    /// Refuses fresh chart-sheet authoring at a checked raw tab index.
    ///
    /// The editor is unchanged when this returns
    /// [`litchi_ograph::Error::Refused`] through [`Error::Graph`].
    /// # Errors
    ///
    /// Returns an error if validation, decoding, encoding, or the requested operation fails.
    pub fn insert_sheet_at(
        &mut self,
        _index: usize,
        _name: impl Into<String>,
        _chart: Chart,
    ) -> Result<()> {
        unsupported_authoring()
    }

    /// Remove a chart-sheet tab. References to that tab cause atomic failure.
    /// # Errors
    ///
    /// Returns an error if validation, decoding, encoding, or the requested operation fails.
    pub fn remove_sheet_at(&mut self, sheet_index: usize) -> Result<Chart> {
        self.ensure_open()?;
        let (_, sheets) = bindings(&self.workbook)?;
        let sheet = sheets
            .iter()
            .find(|value| value.index == sheet_index)
            .ok_or_else(|| invalid_error(BOUNDSHEET, "sheet index was not found"))?;
        if sheet.kind != 2 {
            return invalid(BOUNDSHEET, "selected tab is not a chart sheet");
        }
        let chart_index = self
            .charts
            .iter()
            .position(|value| value.entry.location == Location::ChartSheet { sheet_index })
            .ok_or_else(|| invalid_error(CHART, "chart sheet has no chart"))?;
        let order = (0..sheets.len())
            .filter(|value| *value != sheet_index)
            .map(Some)
            .collect::<Vec<_>>();
        let workbook = rewrite_sheet_directory(&self.workbook, &order, None)?;
        let mut previous = self.install_workbook(workbook)?;
        if chart_index >= previous.len() {
            return invalid(CHART, "removed chart-sheet inventory changed unexpectedly");
        }
        Ok(previous.swap_remove(chart_index).entry.chart)
    }

    /// Reorders workbook tabs by Unicode case-insensitive tab names.
    /// # Errors
    ///
    /// Returns an error if validation, decoding, encoding, or the requested operation fails.
    pub fn reorder_sheets(&mut self, order: &[&str]) -> Result<()> {
        self.ensure_open()?;
        let (_, sheets) = bindings(&self.workbook)?;
        if order.len() != sheets.len() {
            return invalid(BOUNDSHEET, "sheet reorder must contain every tab");
        }
        let mut indexes = Vec::new();
        indexes
            .try_reserve(order.len())
            .map_err(|_error| Error::InvalidData("could not allocate sheet reorder".into()))?;
        let mut seen = HashSet::new();
        for name in order {
            let sheet = sheets
                .iter()
                .find(|value| names_equal(&value.name, name))
                .ok_or_else(|| invalid_error(BOUNDSHEET, "sheet reorder name was not found"))?;
            if !seen.insert(sheet.index) {
                return invalid(BOUNDSHEET, "sheet reorder repeats a tab name");
            }
            indexes.push(sheet.index);
        }
        self.reorder_sheets_at(&indexes)
    }

    /// Reorders all workbook tabs by checked previous zero-based indexes.
    /// # Errors
    ///
    /// Returns an error if validation, decoding, encoding, or the requested operation fails.
    pub fn reorder_sheets_at(&mut self, order: &[usize]) -> Result<()> {
        self.ensure_open()?;
        let count = bindings(&self.workbook)?.1.len();
        if order.len() != count {
            return invalid(BOUNDSHEET, "sheet reorder must contain every tab");
        }
        let mut seen = HashSet::new();
        if order
            .iter()
            .any(|value| *value >= count || !seen.insert(*value))
        {
            return invalid(
                BOUNDSHEET,
                "sheet reorder contains an invalid or repeated tab",
            );
        }
        let workbook = rewrite_sheet_directory(
            &self.workbook,
            &order.iter().copied().map(Some).collect::<Vec<_>>(),
            None,
        )?;
        self.install_workbook(workbook).map(drop)
    }

    /// Refuses replacement authoring until its complete BIFF grammar is available.
    ///
    /// The editor is unchanged when this returns
    /// [`litchi_ograph::Error::Refused`] through [`Error::Graph`].
    /// # Errors
    ///
    /// Returns an error if validation, decoding, encoding, or the requested operation fails.
    pub fn replace(&mut self, _selector: Selector<'_>, _chart: Chart) -> Result<()> {
        unsupported_authoring()
    }

    /// Refuses replacement authoring at a checked low-level host location.
    ///
    /// The editor is unchanged when this returns
    /// [`litchi_ograph::Error::Refused`] through [`Error::Graph`].
    /// # Errors
    ///
    /// Returns an error if validation, decoding, encoding, or the requested operation fails.
    pub fn replace_at(&mut self, _location: &Location, _chart: Chart) -> Result<()> {
        unsupported_authoring()
    }

    /// Removes a chart sheet transactionally and refuses embedded-chart removal.
    ///
    /// Embedded charts participate in the worksheet `OfficeArt` drawing graph;
    /// until that complete ownership is modeled, the editor returns
    /// [`litchi_ograph::Error::Refused`] without mutation.
    /// # Errors
    ///
    /// Returns an error if validation, decoding, encoding, or the requested operation fails.
    pub fn remove(&mut self, selector: Selector<'_>) -> Result<Chart> {
        let location = self
            .resolve(selector)?
            .ok_or_else(|| invalid_error(CHART, "chart selector was not found"))?;
        self.remove_at(&location)
    }

    /// Removes a chart sheet using a checked low-level host location.
    ///
    /// An existing embedded location is validated and then refused atomically
    /// until its complete `OfficeArt` drawing ownership can be rewritten.
    /// # Errors
    ///
    /// Returns an error if validation, decoding, encoding, or the requested operation fails.
    pub fn remove_at(&mut self, location: &Location) -> Result<Chart> {
        self.ensure_open()?;
        if let Location::ChartSheet { sheet_index } = location {
            return self.remove_sheet_at(*sheet_index);
        }
        if self
            .charts
            .iter()
            .all(|value| &value.entry.location != location)
        {
            return Err(invalid_error(CHART, "chart location was not found"));
        }
        unsupported_embedded_mutation()
    }

    /// Validates embedded-chart order on a named worksheet.
    ///
    /// The current identity order is a no-op. A structural reorder is refused
    /// atomically until complete `OfficeArt` drawing ownership is modeled.
    /// # Errors
    ///
    /// Returns an error if validation, decoding, encoding, or the requested operation fails.
    pub fn reorder(&mut self, sheet: &str, order: &[usize]) -> Result<()> {
        self.ensure_open()?;
        let (_, sheets) = bindings(&self.workbook)?;
        let sheet = sheets
            .iter()
            .find(|value| names_equal(&value.name, sheet))
            .ok_or_else(|| invalid_error(BOUNDSHEET, "worksheet name was not found"))?;
        let ids = self
            .charts
            .iter()
            .filter_map(|value| match value.entry.location {
                Location::Embedded {
                    sheet_index,
                    object_id,
                } if sheet_index == sheet.index => Some(object_id),
                _ => None,
            })
            .collect::<Vec<_>>();
        if order.len() != ids.len() {
            return invalid(CHART, "chart reorder must contain every chart");
        }
        let mut seen = HashSet::new();
        let mut object_ids = Vec::new();
        object_ids
            .try_reserve(order.len())
            .map_err(|_error| Error::InvalidData("could not allocate chart reorder".into()))?;
        for index in order {
            let id = ids
                .get(*index)
                .copied()
                .filter(|_| seen.insert(*index))
                .ok_or_else(|| {
                    invalid_error(CHART, "chart reorder index is invalid or repeated")
                })?;
            object_ids.push(id);
        }
        self.reorder_at(sheet.index, &object_ids)
    }

    /// Validates embedded-chart order using checked worksheet and Obj identifiers.
    ///
    /// The current identity order is a no-op. A structural reorder is refused
    /// atomically until complete `OfficeArt` drawing ownership is modeled.
    /// # Errors
    ///
    /// Returns an error if validation, decoding, encoding, or the requested operation fails.
    pub fn reorder_at(&mut self, sheet_index: usize, object_ids: &[u16]) -> Result<()> {
        self.ensure_open()?;
        let (_, sheets) = bindings(&self.workbook)?;
        let sheet = sheets
            .iter()
            .find(|value| value.index == sheet_index)
            .ok_or_else(|| invalid_error(BOUNDSHEET, "worksheet index was not found"))?;
        if sheet.kind != 0 {
            return invalid(BOUNDSHEET, "embedded charts require a worksheet tab");
        }
        let slots = self
            .charts
            .iter()
            .enumerate()
            .filter_map(|(i, value)| match value.entry.location {
                Location::Embedded {
                    sheet_index: sheet, ..
                } if sheet == sheet_index => Some(i),
                _ => None,
            })
            .collect::<Vec<_>>();
        if slots.len() != object_ids.len() {
            return invalid(
                CHART,
                "reorder must include every embedded chart on the worksheet",
            );
        }
        let mut available = slots.clone();
        let mut current = Vec::new();
        current
            .try_reserve_exact(slots.len())
            .map_err(|_error| Error::InvalidData("could not allocate chart reorder".into()))?;
        for index in &slots {
            let object_id = self
                .charts
                .get(*index)
                .and_then(|value| match value.entry.location {
                    Location::Embedded { object_id, .. } => Some(object_id),
                    Location::ChartSheet { .. } => None,
                })
                .ok_or_else(|| invalid_error(CHART, "chart reorder slot is invalid"))?;
            current.push(object_id);
        }
        for id in object_ids {
            let position = available
                .iter()
                .position(|index| {
                    self.charts.get(*index).is_some_and(|value| {
                        matches!(
                            value.entry.location,
                            Location::Embedded { object_id, .. } if object_id == *id
                        )
                    })
                })
                .ok_or_else(|| {
                    invalid_error(CHART, "reorder contains an unknown or repeated object ID")
                })?;
            available.remove(position);
        }
        if current == object_ids {
            return Ok(());
        }
        unsupported_embedded_mutation()
    }

    /// The rewritten compound-file allocation (the codec-level output).
    pub(crate) fn finish(mut self) -> Result<Vec<u8>> {
        self.ensure_open()?;
        let package = self
            .package
            .as_ref()
            .ok_or_else(|| Error::InvalidData("chart edit lost its object package".into()))?;
        crate::scoped::object_editor_bytes(package)
    }

    /// Validate the staged chart edits and publish them as a new package.
    ///
    /// # Errors
    ///
    /// Returns an error when the edited compound file cannot be rendered or
    /// republished, or [`Error::Signed`] for a changed signed workbook.
    pub fn commit(mut self) -> Result<Commit> {
        self.ensure_open()?;
        let base = self.base.clone();
        let before = self
            .package
            .as_ref()
            .ok_or_else(|| Error::InvalidData("chart edit lost its object package".into()))?
            .source_shared();
        let after = self.finish()?;
        let package = crate::scoped::publish(base, &before, &after)?;
        let patch = Patch {
            before: Arc::from(before.as_slice()),
            after: Arc::from(after),
        };
        let diagnostics = Diagnostics::new(!patch.is_noop());
        Ok(Commit::new(package, patch, diagnostics))
    }

    #[cfg(test)]
    fn commit_fixture(&mut self, original: &[StoredChart], mut desired: Vec<Entry>) -> Result<()> {
        if desired.len() > self.limits.max_charts {
            return invalid(CHART, "chart count exceeds limit");
        }
        let workbook = rewrite_workbook_charts(&self.workbook, original, &desired, self.limits)?;
        let reparsed = parse_workbook_charts(&workbook, self.limits, None, false)?;
        let actual = reparsed.iter().map(|v| v.entry.clone()).collect::<Vec<_>>();
        // A serialized title also contributes its Text and ObjectLink
        // records to the parser's retained formatting and opaque records.
        for entry in &mut desired {
            if entry.chart.title.is_some() {
                entry.chart.data_labels.insert(
                    0,
                    super::Label {
                        record_type: super::wire::TEXT,
                        data: vec![0; 32],
                    },
                );
                entry.chart.unknown_records.push(super::Raw {
                    record_type: super::wire::OBJECT_LINK,
                    data: vec![1, 0, 0, 0, 0, 0],
                });
            }
        }
        if actual != desired {
            return invalid(
                CHART,
                "rewritten chart substreams failed typed round-trip validation",
            );
        }
        let workbook: Arc<[u8]> = workbook.into();
        self.package
            .as_mut()
            .ok_or_else(|| Error::InvalidData("chart edit lost its object package".into()))?
            .put_stream_shared(&self.workbook_path, Arc::clone(&workbook))?;
        self.workbook = workbook;
        self.charts = reparsed;
        Ok(())
    }

    fn install_workbook(&mut self, workbook: Vec<u8>) -> Result<Vec<StoredChart>> {
        if workbook.len() > self.limits.max_workbook_bytes {
            return invalid(CHART, "rewritten Workbook exceeds limit");
        }
        let charts = parse_workbook_charts(&workbook, self.limits, None, false)?;
        let workbook: Arc<[u8]> = workbook.into();
        self.package
            .as_mut()
            .ok_or_else(|| Error::InvalidData("chart edit lost its object package".into()))?
            .put_stream_shared(&self.workbook_path, Arc::clone(&workbook))?;
        self.workbook = workbook;
        Ok(std::mem::replace(&mut self.charts, charts))
    }

    pub(crate) fn resolve(&mut self, selector: Selector<'_>) -> Result<Option<Location>> {
        self.ensure_open()?;
        let (_, sheets) = bindings(&self.workbook)?;
        match selector {
            Selector::Sheet(name) => Ok(sheets
                .iter()
                .find(|sheet| sheet.kind == 2 && names_equal(&sheet.name, name))
                .map(|sheet| Location::ChartSheet {
                    sheet_index: sheet.index,
                })),
            Selector::Embedded { sheet, index } => {
                let Some(sheet) = sheets
                    .iter()
                    .find(|value| value.kind == 0 && names_equal(&value.name, sheet))
                else {
                    return Ok(None);
                };
                Ok(self
                    .charts
                    .iter()
                    .filter(|value| value.entry.location.sheet_index() == sheet.index)
                    .filter_map(|value| match value.entry.location {
                        Location::Embedded { .. } => Some(value.entry.location.clone()),
                        Location::ChartSheet { .. } => None,
                    })
                    .nth(index))
            },
        }
    }
}

/// A published chart edit: the new package, its exact whole-package patch and
/// diagnostics.
pub type Commit = litchi_core::edit::Commit<crate::Package, Patch>;

/// Content-free diagnostics of one chart commit.
pub use litchi_core::edit::Diagnostics;

/// A chart edit limit dimension: the bounds of [`Limits`].
#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum LimitKind {
    /// The Workbook stream bytes the chart edit reads and writes.
    WorkbookBytes,
    /// The chart substreams of one workbook.
    Charts,
}

/// Per-edit configuration of a chart edit.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub struct EditOptions {
    limits: Limits,
}

impl EditOptions {
    /// Default options: the default chart bounds.
    #[must_use]
    pub fn new() -> Self {
        Self::default()
    }

    /// Select the chart bounds.
    #[must_use]
    pub const fn limits(mut self, limits: Limits) -> Self {
        self.limits = limits;
        self
    }

    /// The selected chart bounds.
    #[must_use]
    pub const fn limits_value(&self) -> Limits {
        self.limits
    }
}

/// An exact, reversible whole-package chart patch.
#[derive(Clone, PartialEq, Eq)]
pub struct Patch {
    before: Arc<[u8]>,
    after: Arc<[u8]>,
}

impl std::fmt::Debug for Patch {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter
            .debug_struct("Patch")
            .field("before_bytes", &self.before.len())
            .field("after_bytes", &self.after.len())
            .finish()
    }
}

impl Patch {
    /// Whether applying the patch changes nothing.
    #[must_use]
    pub fn is_noop(&self) -> bool {
        self.before == self.after
    }

    /// The patch that undoes this one.
    #[must_use]
    pub fn inverse(&self) -> Self {
        Self {
            before: Arc::clone(&self.after),
            after: Arc::clone(&self.before),
        }
    }

    /// The exact package bytes the patch applies to.
    #[must_use]
    pub fn before(&self) -> &[u8] {
        &self.before
    }

    /// The exact package bytes the patch produces.
    #[must_use]
    pub fn after(&self) -> &[u8] {
        &self.after
    }
}

impl crate::Package {
    /// Reads chart sheets and embedded charts at a zero-based workbook tab position.
    ///
    /// # Errors
    ///
    /// Returns a typed error for an invalid position, a malformed chart, or a
    /// workbook or chart exceeding the chart reader's bounds.
    pub fn sheet_charts(&self, sheet: usize) -> crate::package::Result<Vec<Entry>> {
        Ok(self
            .read_sheet_charts(sheet, false)?
            .into_iter()
            .map(|stored| stored.entry)
            .collect())
    }

    /// Read charts and their additional layout and caption properties in drawing order.
    ///
    /// # Errors
    ///
    /// Returns the same sheet, record and limit errors as [`Self::sheet_charts`].
    pub fn sheet_charts_with_details(
        &self,
        sheet: usize,
    ) -> crate::package::Result<Vec<(Entry, super::ChartDetails)>> {
        let mut charts = self.read_sheet_charts(sheet, true)?;
        if !charts.is_empty()
            && let Ok(reader) = self.reader_ref()
        {
            let mut budget = Limits::default().max_cached_values;
            for stored in &mut charts {
                series::links::resolve(
                    reader,
                    &stored.entry.chart,
                    &mut stored.details.series,
                    &mut budget,
                );
            }
        }
        Ok(charts
            .into_iter()
            .map(|stored| (stored.entry, stored.details))
            .collect())
    }

    fn read_sheet_charts(
        &self,
        sheet: usize,
        details: bool,
    ) -> crate::package::Result<Vec<StoredChart>> {
        if self.sheet_catalog()?.get(sheet).is_none() {
            return Err(crate::package::Error::Reader(Error::WorksheetNotFound(
                sheet.to_string(),
            )));
        }
        if self.legacy_version().is_some() {
            return Ok(Vec::new());
        }
        let bytes = self.workbook_stream()?;
        let limits = Limits::default();
        if bytes.len() > limits.max_workbook_bytes {
            return Err(crate::package::Error::Reader(Error::Limit {
                kind: crate::LimitKind::StreamBytes,
                observed: bytes.len() as u64,
                maximum: limits.max_workbook_bytes as u64,
            }));
        }
        let charts = parse_workbook_charts(&bytes, limits, Some(sheet), details)
            .map_err(crate::package::Error::Reader)?;
        remember_repairs(self, &charts);
        Ok(charts)
    }

    /// Start a chart edit of this package with the default chart bounds.
    ///
    /// # Errors
    ///
    /// Returns an error for an encrypted workbook or a malformed chart
    /// inventory.
    pub fn edit_charts(&self) -> Result<Edit> {
        self.edit_charts_with_options(EditOptions::default())
    }

    /// Start a chart edit of this package under explicit chart bounds.
    ///
    /// # Errors
    ///
    /// Returns the same errors as [`Self::edit_charts`], or a limit error
    /// when the package exceeds `options`.
    pub fn edit_charts_with_options(&self, options: EditOptions) -> Result<Edit> {
        self.refuse_read_only("edit charts")?;
        Edit::lazy(self, options.limits_value())
    }

    /// Replay a chart patch onto the exact package it was made from.
    ///
    /// # Errors
    ///
    /// Returns [`Error::PatchConflict`] when this package is not the patch's
    /// source, or [`Error::Signed`] for a changed signed workbook.
    pub fn apply_charts(&self, patch: &Patch) -> Result<Commit> {
        self.refuse_read_only("apply a chart patch")?;
        crate::scoped::replay_source(self, patch.before(), "edit chart")?;
        let package = crate::scoped::publish(Some(self.clone()), patch.before(), patch.after())?;
        Ok(Commit::new(
            package,
            patch.clone(),
            Diagnostics::new(!patch.is_noop()),
        ))
    }
}

/// The Obj identifier assigned to the chart embedded in a test-only workbook.
#[cfg(test)]
pub(super) const GENERATED_CHART_OBJECT_ID: u16 = 1;
/// BIFF record type marking the workbook-globals substream.
#[cfg(test)]
const BOF_WORKBOOK_GLOBALS: u16 = 0x0005;
/// BIFF record type marking a worksheet substream.
#[cfg(test)]
const BOF_WORKSHEET: u16 = 0x0010;
/// Sheet name of the single worksheet hosting a test-only embedded chart.
#[cfg(test)]
const GENERATED_SHEET_NAME: &str = "Sheet1";

/// Refuses fresh standalone BIFF8 chart-workbook authoring.
///
/// This public entry point returns [`litchi_ograph::Error::Refused`]
/// through [`Error::Graph`] until the complete Office-compatible chart
/// grammar is implemented.
/// # Errors
///
/// Returns an error if validation, decoding, encoding, or the requested operation fails.
pub fn build_workbook(_chart: Chart, _limits: Limits) -> Result<Vec<u8>> {
    unsupported_authoring()
}

/// Builds the abbreviated workbook used only to exercise the private parser.
#[cfg(test)]
pub(super) fn build_workbook_fixture(chart: Chart, limits: Limits) -> Result<Vec<u8>> {
    validate_limits(limits)?;
    let mut package = litchi_cfb::OleWriter::new();
    package.create_stream(&["Workbook"], &minimal_workbook_stream()?)?;
    let mut bytes = std::io::Cursor::new(Vec::new());
    package.write_to(&mut bytes)?;
    let mut editor = Edit::open(bytes.into_inner(), limits)?;
    editor.insert_fixture_at(0, GENERATED_CHART_OBJECT_ID, 0, chart)?;
    editor.finish()
}

/// A minimal one-worksheet BIFF8 `Workbook` stream accepted by the chart
/// editor: workbook globals with a single `BoundSheet` directory entry
/// followed by an empty worksheet substream.
#[cfg(test)]
fn minimal_workbook_stream() -> Result<Vec<u8>> {
    let mut output = record(BOF, &bof_body(BOF_WORKBOOK_GLOBALS))?;
    let bound_offset_position = output.len() + 4;
    output.extend(record(
        BOUNDSHEET,
        &bound_sheet_body(GENERATED_SHEET_NAME, 0)?,
    )?);
    output.extend(record(EOF, &[])?);
    let sheet_offset = u32::try_from(output.len())
        .map_err(|_error| Error::InvalidData("BoundSheet offset exceeds u32".into()))?;
    output[bound_offset_position..bound_offset_position + 4]
        .copy_from_slice(&sheet_offset.to_le_bytes());
    output.extend(record(BOF, &bof_body(BOF_WORKSHEET))?);
    output.extend(record(EOF, &[])?);
    Ok(output)
}

fn rewrite_sheet_directory(
    input: &[u8],
    order: &[Option<usize>],
    insert: Option<(usize, Vec<u8>, Vec<u8>)>,
) -> Result<Vec<u8>> {
    let (_, sheets) = bindings(input)?;
    let old_count = sheets.len();
    let mut logical = vec![None; old_count];
    for sheet in &sheets {
        *logical
            .get_mut(sheet.index)
            .ok_or_else(|| invalid_error(BOUNDSHEET, "sheet directory index is invalid"))? =
            Some((sheet.kind, input[sheet.start..sheet.end].to_vec()));
    }
    let globals_end = sheets
        .iter()
        .map(|value| value.start)
        .min()
        .ok_or_else(|| invalid_error(BOUNDSHEET, "workbook has no sheet substreams"))?;
    let global_ranges = ranges(&input[..globals_end])?;
    let old_bounds = global_ranges
        .iter()
        .filter(|value| value.kind == BOUNDSHEET)
        .map(|value| input[value.body_start..value.body_end].to_vec())
        .collect::<Vec<_>>();
    if old_bounds.len() != old_count {
        return invalid(BOUNDSHEET, "BoundSheet directory count mismatch");
    }
    let mut tabs = Vec::new();
    for old in order {
        let index = old
            .ok_or_else(|| invalid_error(BOUNDSHEET, "unexpected empty sheet permutation slot"))?;
        let (_, stream) = logical
            .get(index)
            .and_then(Clone::clone)
            .ok_or_else(|| invalid_error(BOUNDSHEET, "sheet permutation target is missing"))?;
        let bound = old_bounds
            .get(index)
            .cloned()
            .ok_or_else(|| invalid_error(BOUNDSHEET, "BoundSheet index is invalid"))?;
        tabs.push((Some(index), bound, stream));
    }
    if let Some((index, bound, stream)) = insert {
        if index > tabs.len() {
            return invalid(BOUNDSHEET, "inserted chart-sheet index is out of range");
        }
        tabs.insert(index, (None, bound, stream));
    }
    if tabs.is_empty() {
        return invalid(BOUNDSHEET, "workbook must retain at least one sheet");
    }
    let mut old_to_new = vec![None; old_count];
    for (new, (old, _, _)) in tabs.iter().enumerate() {
        if let Some(old) = old {
            *old_to_new
                .get_mut(*old)
                .ok_or_else(|| invalid_error(BOUNDSHEET, "sheet permutation index is invalid"))? =
                Some(new);
        }
    }
    let insert_index = tabs.iter().position(|value| value.0.is_none());
    let globals = rewrite_chart_globals(&input[..globals_end], &tabs, &old_to_new, insert_index)?;
    let mut output = globals.bytes;
    let mut offsets = Vec::with_capacity(tabs.len());
    for (_, _, stream) in &tabs {
        offsets.push(output.len());
        output.extend_from_slice(stream);
    }
    for (position, offset) in globals.bound_positions.into_iter().zip(offsets) {
        output[position..position + 4].copy_from_slice(
            &u32::try_from(offset)
                .map_err(|_error| Error::InvalidData("BoundSheet offset exceeds u32".into()))?
                .to_le_bytes(),
        );
    }
    Ok(output)
}

struct RewrittenGlobals {
    bytes: Vec<u8>,
    bound_positions: Vec<usize>,
}

fn rewrite_chart_globals(
    input: &[u8],
    tabs: &[(Option<usize>, Vec<u8>, Vec<u8>)],
    old_to_new: &[Option<usize>],
    insert_index: Option<usize>,
) -> Result<RewrittenGlobals> {
    let records = ranges(input)?;
    let mut output = Vec::new();
    let mut bound_positions = Vec::new();
    let mut bounds_written = false;
    let internal_books = internal_sup_books(input, &records)?;
    let rr_ids = records
        .iter()
        .find(|value| value.kind == RR_TAB_ID)
        .map(|value| parse_rr_tab_ids(&input[value.body_start..value.body_end], old_to_new.len()))
        .transpose()?;
    for value in records {
        let data = &input[value.body_start..value.body_end];
        if value.kind == BOUNDSHEET {
            if bounds_written {
                continue;
            }
            bounds_written = true;
            for (_, body, _) in tabs {
                let mut body = body.clone();
                body[..4].fill(0);
                bound_positions.push(output.len() + 4);
                output.extend(record(BOUNDSHEET, &body)?);
            }
            continue;
        }
        let rewritten = match value.kind {
            WINDOW1 => remap_window1(data, old_to_new)?,
            RR_TAB_ID => write_rr_tab_ids(
                rr_ids.as_ref().ok_or_else(|| {
                    invalid_error(RR_TAB_ID, "RRTabId record inventory is missing")
                })?,
                tabs,
            )?,
            SUP_BOOK if data.len() == 4 && u16_at(data, 2)? == 0x0401 => {
                let mut value = data.to_vec();
                value[..2].copy_from_slice(
                    &u16::try_from(tabs.len())
                        .map_err(|_error| Error::InvalidData("sheet count exceeds u16".into()))?
                        .to_le_bytes(),
                );
                value
            },
            EXTERN_SHEET => remap_extern_sheet(data, &internal_books, old_to_new, insert_index)?,
            LBL => remap_lbl(data, old_to_new)?,
            _ => data.to_vec(),
        };
        output.extend(record(value.kind, &rewritten)?);
    }
    if !bounds_written {
        return invalid(BOUNDSHEET, "workbook globals contain no BoundSheet records");
    }
    Ok(RewrittenGlobals {
        bytes: output,
        bound_positions,
    })
}

pub(crate) fn internal_sup_books(input: &[u8], records: &[Range]) -> Result<HashSet<u16>> {
    let mut result = HashSet::new();
    let mut ordinal = 0u16;
    for value in records {
        if value.kind != SUP_BOOK {
            continue;
        }
        let data = &input[value.body_start..value.body_end];
        if data.len() == 4 && u16_at(data, 2)? == 0x0401 {
            result.insert(ordinal);
        }
        ordinal = ordinal
            .checked_add(1)
            .ok_or_else(|| Error::InvalidData("SupBook count overflow".into()))?;
    }
    Ok(result)
}

pub(super) fn remap_extern_sheet(
    data: &[u8],
    internal: &HashSet<u16>,
    old_to_new: &[Option<usize>],
    insert_index: Option<usize>,
) -> Result<Vec<u8>> {
    if data.len() < 2 {
        return invalid(EXTERN_SHEET, "ExternSheet is truncated");
    }
    let count = usize::from(u16_at(data, 0)?);
    if data.len() != 2 + count * 6 {
        return invalid(EXTERN_SHEET, "ExternSheet count does not match payload");
    }
    let mut output = data.to_vec();
    for index in 0..count {
        let offset = 2 + index * 6;
        if !internal.contains(&u16_at(data, offset)?) {
            continue;
        }
        let first = u16_at(data, offset + 2)?;
        let last = u16_at(data, offset + 4)?;
        if matches!(first, 0xfffe | 0xffff) || matches!(last, 0xfffe | 0xffff) {
            continue;
        }
        let first = usize::from(first);
        let last = usize::from(last);
        if first > last || last >= old_to_new.len() {
            return invalid(EXTERN_SHEET, "internal ExternSheet range is invalid");
        }
        if insert_index.is_some_and(|insert| first < insert && insert <= last) {
            return invalid(
                EXTERN_SHEET,
                "cannot insert a sheet inside an existing 3-D formula range",
            );
        }
        let mapped = (first..=last)
            .map(|old| {
                old_to_new.get(old).copied().flatten().ok_or_else(|| {
                    invalid_error(
                        EXTERN_SHEET,
                        "cannot remove a sheet referenced by a formula",
                    )
                })
            })
            .collect::<Result<Vec<_>>>()?;
        let minimum = *mapped
            .iter()
            .min()
            .ok_or_else(|| invalid_error(EXTERN_SHEET, "empty 3-D formula range"))?;
        let maximum = *mapped
            .iter()
            .max()
            .ok_or_else(|| invalid_error(EXTERN_SHEET, "empty 3-D formula range"))?;
        if maximum - minimum + 1 != mapped.len() {
            return invalid(
                EXTERN_SHEET,
                "sheet reorder would make a 3-D formula range noncontiguous",
            );
        }
        output[offset + 2..offset + 4]
            .copy_from_slice(&crate::utils::truncate_usize_to_u16(minimum).to_le_bytes());
        output[offset + 4..offset + 6]
            .copy_from_slice(&crate::utils::truncate_usize_to_u16(maximum).to_le_bytes());
    }
    Ok(output)
}

pub(crate) fn remap_lbl(data: &[u8], old_to_new: &[Option<usize>]) -> Result<Vec<u8>> {
    if data.len() < 10 {
        return invalid(LBL, "Lbl is truncated");
    }
    let scope = usize::from(u16_at(data, 8)?);
    if scope == 0 {
        return Ok(data.to_vec());
    }
    let old = scope - 1;
    let new =
        old_to_new.get(old).copied().flatten().ok_or_else(|| {
            invalid_error(LBL, "cannot remove a sheet owning a scoped defined name")
        })?;
    let mut output = data.to_vec();
    output[8..10].copy_from_slice(
        &u16::try_from(new + 1)
            .map_err(|_error| Error::InvalidData("Lbl sheet scope exceeds u16".into()))?
            .to_le_bytes(),
    );
    Ok(output)
}

pub(crate) fn remap_window1(data: &[u8], old_to_new: &[Option<usize>]) -> Result<Vec<u8>> {
    if data.len() != 18 {
        return invalid(WINDOW1, "Window1 must contain 18 bytes");
    }
    let mut output = data.to_vec();
    for offset in [10usize, 12] {
        let old = usize::from(u16_at(data, offset)?);
        let new = old_to_new
            .get(old)
            .copied()
            .flatten()
            .unwrap_or_else(|| old_to_new.iter().flatten().copied().min().unwrap_or(0));
        output[offset..offset + 2]
            .copy_from_slice(&crate::utils::truncate_usize_to_u16(new).to_le_bytes());
    }
    let selected = usize::from(u16_at(data, 14)?).clamp(1, old_to_new.iter().flatten().count());
    output[14..16].copy_from_slice(&crate::utils::truncate_usize_to_u16(selected).to_le_bytes());
    Ok(output)
}

pub(crate) fn parse_rr_tab_ids(data: &[u8], count: usize) -> Result<Vec<u16>> {
    if data.len() != count * 2 {
        return invalid(RR_TAB_ID, "RRTabId count does not match BoundSheet count");
    }
    (0..count).map(|index| u16_at(data, index * 2)).collect()
}
pub(crate) fn write_rr_tab_ids(
    old: &[u16],
    tabs: &[(Option<usize>, Vec<u8>, Vec<u8>)],
) -> Result<Vec<u8>> {
    let next = old
        .iter()
        .copied()
        .max()
        .unwrap_or(0)
        .checked_add(1)
        .ok_or_else(|| Error::InvalidData("RRTabId identifier overflow".into()))?;
    let mut output = Vec::new();
    for (old_index, _, _) in tabs {
        let value = match old_index {
            Some(index) => old
                .get(*index)
                .copied()
                .ok_or_else(|| invalid_error(RR_TAB_ID, "RRTabId index is invalid"))?,
            None => next,
        };
        output.extend(value.to_le_bytes());
    }
    Ok(output)
}
pub(crate) fn names_equal(left: &str, right: &str) -> bool {
    crate::sheet_name::equivalent(left, right)
}
#[cfg(test)]
pub(crate) fn validate_sheet_name(name: &str) -> Result<()> {
    let count = name.encode_utf16().count();
    if !(1..=31).contains(&count)
        || name.chars().any(|value| {
            matches!(
                value,
                '\0' | '\u{0003}' | ':' | '\\' | '*' | '?' | '/' | '[' | ']'
            )
        })
        || name.starts_with('\'')
        || name.ends_with('\'')
    {
        return invalid(BOUNDSHEET, "invalid chart-sheet name");
    }
    Ok(())
}
#[cfg(test)]
pub(crate) fn bound_sheet_body(name: &str, kind: u8) -> Result<Vec<u8>> {
    validate_sheet_name(name)?;
    let units = name.encode_utf16().collect::<Vec<_>>();
    let wide = units.iter().any(|v| *v > 255);
    let mut output = vec![0; 6];
    output[5] = kind;
    output.push(units.len() as u8);
    output.push(u8::from(wide));
    if wide {
        for value in units {
            output.extend(value.to_le_bytes());
        }
    } else {
        output.extend(units.into_iter().map(|v| v as u8));
    }
    Ok(output)
}
pub(crate) fn bound_sheet_name(data: &[u8]) -> Result<String> {
    if data.len() < 8 {
        return invalid(BOUNDSHEET, "BoundSheet is truncated");
    }
    parse_biff8_string(&data[6..]).map_err(|_error| Error::InvalidRecord {
        record_type: BOUNDSHEET,
        message: "invalid BoundSheet name".into(),
    })
}

fn selected_chart(stream: &[u8], location: &Location, limits: Limits) -> Result<StoredChart> {
    if stream.len() > limits.max_workbook_bytes {
        return Err(Error::Limit {
            kind: crate::LimitKind::StreamBytes,
            observed: stream.len() as u64,
            maximum: limits.max_workbook_bytes as u64,
        });
    }
    let mut matches = parse_workbook_charts(stream, limits, Some(location.sheet_index()), true)?
        .into_iter()
        .filter(|chart| chart.entry.location == *location);
    let chart = matches.next().ok_or_else(|| {
        Error::refused(
            RefusalKind::NotFound,
            "edit chart",
            "the chart location is absent from this workbook",
        )
    })?;
    if matches.next().is_some() {
        return Err(Error::refused(
            RefusalKind::UnsupportedTarget,
            "edit chart",
            "the worksheet has more than one chart with this object identifier",
        ));
    }
    Ok(chart)
}

fn parse_workbook_charts(
    input: &[u8],
    limits: Limits,
    selected: Option<usize>,
    include_details: bool,
) -> Result<Vec<StoredChart>> {
    let (_, sheets) = bindings(input)?;
    let mut output = Vec::new();
    for sheet in sheets
        .iter()
        .filter(|sheet| selected.is_none_or(|i| i == sheet.index))
    {
        if sheet.kind == 2 {
            let bytes = &input[sheet.start..sheet.end];
            let chart_ref = GraphChartRef::open(bytes, chart_scan_limits(limits))
                .map_err(|error| graph_error(BOF, error))?;
            if chart_ref.kind() != GraphChartKind::Excel {
                return invalid(BOF, "chart sheet uses a non-Excel chart grammar");
            }
            let mut details = super::ChartDetails::default();
            let mut repairs = crate::ToleranceReport::default();
            let chart = parse_with_details(
                chart_ref.as_bytes(),
                limits,
                include_details.then_some(&mut details),
                sheet.start,
                &mut repairs,
            )?;
            output.push(StoredChart {
                repairs,
                details,
                entry: Entry {
                    location: Location::ChartSheet {
                        sheet_index: sheet.index,
                    },
                    chart,
                },
                start: sheet.start,
                end: sheet.end,
                #[cfg(test)]
                object: None,
            });
            continue;
        }
        if sheet.kind != 0 {
            continue;
        }
        let bytes = &input[sheet.start..sheet.end];
        // The worksheet's BIFF records have a workbook budget. Apply the
        // per-chart record ceiling only to its nested chart BOF…EOF.
        let mut pending_object = None;
        let mut chart_start = None;
        let mut depth = 0_usize;
        for record in workbook_records(bytes)? {
            let record = record.map_err(|error| Error::InvalidData(error.to_string()))?;
            let offset = record.offset();
            let end = sheet.start + offset + record.encoded().len();
            match record.kind().get() {
                OBJ if depth == 1 => {
                    pending_object = parse_chart_object(record.payload())?
                        .map(|id| (id, sheet.start + offset, end));
                },
                BOF => {
                    if depth == 1 && is_chart_bof(record.payload()) {
                        chart_start = Some(offset);
                    }
                    depth += 1;
                },
                EOF => {
                    depth = depth
                        .checked_sub(1)
                        .ok_or_else(|| invalid_error(EOF, "unmatched worksheet EOF"))?;
                    if depth != 1 {
                        continue;
                    }
                    let Some(start) = chart_start.take() else {
                        continue;
                    };
                    let object = pending_object.take().ok_or_else(|| {
                        invalid_error(OBJ, "embedded chart BOF has no preceding chart Obj/FtCmo")
                    })?;
                    if output.len() >= limits.max_charts {
                        return invalid(CHART, "chart count exceeds limit");
                    }
                    let chart_ref = GraphChartRef::open(
                        &input[sheet.start + start..end],
                        chart_scan_limits(limits),
                    )
                    .map_err(|error| graph_error(BOF, error))?;
                    let mut details = super::ChartDetails::default();
                    let mut repairs = crate::ToleranceReport::default();
                    let chart = parse_with_details(
                        chart_ref.as_bytes(),
                        limits,
                        include_details.then_some(&mut details),
                        sheet.start + start,
                        &mut repairs,
                    )?;
                    output.push(StoredChart {
                        repairs,
                        details,
                        entry: Entry {
                            location: Location::Embedded {
                                sheet_index: sheet.index,
                                object_id: object.0,
                            },
                            chart,
                        },
                        start: sheet.start + start,
                        end,
                        #[cfg(test)]
                        object: Some((object.1, object.2)),
                    });
                },
                _ => {},
            }
        }
        if depth != 0 {
            return invalid(BOF, "worksheet substream has no matching EOF");
        }
    }
    if output.len() > limits.max_charts {
        return invalid(CHART, "chart count exceeds limit");
    }
    Ok(output)
}

fn replace_chart_sheet_stream(
    input: &[u8],
    sheet_index: usize,
    start: usize,
    end: usize,
    replacement: &[u8],
    limits: Limits,
) -> Result<Vec<u8>> {
    let (_, sheets) = bindings(input)?;
    let sheet = sheets
        .iter()
        .find(|value| value.index == sheet_index)
        .ok_or_else(|| invalid_error(BOUNDSHEET, "chart-sheet index was not found"))?;
    if sheet.kind != 2 || sheet.start != start || sheet.end != end || start > end {
        return invalid(CHART, "chart-sheet source range is stale or invalid");
    }
    let old_len = end
        .checked_sub(start)
        .ok_or_else(|| Error::InvalidData("chart-sheet length underflow".into()))?;
    let mut output = Vec::with_capacity(
        input
            .len()
            .checked_sub(old_len)
            .and_then(|value| value.checked_add(replacement.len()))
            .ok_or_else(|| Error::InvalidData("rewritten Workbook size overflow".into()))?,
    );
    output.extend_from_slice(&input[..start]);
    output.extend_from_slice(replacement);
    output.extend_from_slice(&input[end..]);

    let global_end = sheets
        .iter()
        .map(|value| value.start)
        .min()
        .ok_or_else(|| invalid_error(BOUNDSHEET, "workbook has no sheet substreams"))?;
    let old_len = u32::try_from(old_len)
        .map_err(|_error| Error::InvalidData("chart-sheet length exceeds u32".into()))?;
    let new_len = u32::try_from(replacement.len())
        .map_err(|_error| Error::InvalidData("replacement chart length exceeds u32".into()))?;
    for value in ranges(&input[..global_end])? {
        if value.kind != BOUNDSHEET {
            continue;
        }
        let old_offset = u32_at(&input[value.body_start..value.body_end], 0)?;
        let new_offset = if usize::try_from(old_offset).unwrap_or(usize::MAX) > start {
            old_offset
                .checked_sub(old_len)
                .and_then(|value| value.checked_add(new_len))
                .ok_or_else(|| Error::InvalidData("BoundSheet offset adjustment overflow".into()))?
        } else {
            old_offset
        };
        output[value.body_start..value.body_start + 4].copy_from_slice(&new_offset.to_le_bytes());
    }
    if output.len() > limits.max_workbook_bytes {
        return invalid(CHART, "rewritten Workbook exceeds chart editor limit");
    }
    Ok(output)
}

fn patch_chart_stream(
    input: &[u8],
    start: usize,
    end: usize,
    replacement: &[u8],
    limits: Limits,
) -> Result<Vec<u8>> {
    if start > end || end > input.len() || replacement.len() != end.saturating_sub(start) {
        return Err(Error::refused(
            RefusalKind::UnsupportedOperation,
            "edit chart",
            "chart-area replacement changed the source stream allocation",
        ));
    }
    let mut output = input.to_vec();
    output[start..end].copy_from_slice(replacement);
    if output.len() > limits.max_workbook_bytes {
        return invalid(CHART, "rewritten Workbook exceeds chart editor limit");
    }
    Ok(output)
}

#[cfg(test)]
fn rewrite_workbook_charts(
    input: &[u8],
    original: &[StoredChart],
    desired: &[Entry],
    limits: Limits,
) -> Result<Vec<u8>> {
    let (refs, sheets) = bindings(input)?;
    let mut output = input[..sheets.first().map_or(input.len(), |v| v.start)].to_vec();
    let mut new_offsets = HashMap::new();
    for sheet in &sheets {
        new_offsets.insert(sheet.start, output.len());
        let existing = original
            .iter()
            .filter(|v| v.entry.location.sheet_index() == sheet.index)
            .collect::<Vec<_>>();
        let wanted = desired
            .iter()
            .filter(|v| v.location.sheet_index() == sheet.index)
            .collect::<Vec<_>>();
        let changed = existing.iter().map(|v| &v.entry).collect::<Vec<_>>() != wanted;
        if sheet.kind == 2 {
            if !changed {
                output.extend_from_slice(&input[sheet.start..sheet.end]);
                continue;
            }
            let current = existing
                .first()
                .ok_or_else(|| invalid_error(CHART, "chart sheet has no parsed chart"))?;
            let replacement = wanted
                .iter()
                .find(|v| v.location == current.entry.location)
                .ok_or_else(|| invalid_error(CHART, "chart sheet removal is not supported"))?;
            output.extend(serialize_chart(&replacement.chart, limits)?);
            continue;
        }
        if !changed {
            output.extend_from_slice(&input[sheet.start..sheet.end]);
            continue;
        }
        if sheet.kind != 0 {
            return invalid(CHART, "embedded charts can only be written to worksheets");
        }
        let mut remove = Vec::new();
        for value in &existing {
            remove.push((value.start, value.end));
            if let Some(range) = value.object {
                remove.push(range);
            }
        }
        remove.sort_unstable();
        let segment = &input[sheet.start..sheet.end];
        let records = ranges(segment)?;
        let eof = records
            .iter()
            .rfind(|v| v.kind == EOF)
            .ok_or_else(|| invalid_error(EOF, "worksheet has no EOF"))?
            .start
            + sheet.start;
        let mut cursor = sheet.start;
        for (start, end) in remove {
            if start < cursor || end > sheet.end {
                return invalid(CHART, "overlapping chart/object ranges");
            }
            if start >= eof {
                break;
            }
            output.extend_from_slice(&input[cursor..start]);
            cursor = end;
        }
        if cursor > eof {
            return invalid(CHART, "chart range crosses worksheet EOF");
        }
        output.extend_from_slice(&input[cursor..eof]);
        for value in wanted {
            let object_id = match value.location {
                Location::Embedded { object_id, .. } => object_id,
                _ => return invalid(CHART, "chart sheet cannot be embedded"),
            };
            output.extend(chart_object_record(object_id)?);
            output.extend(serialize_chart(&value.chart, limits)?);
        }
        output.extend_from_slice(&input[eof..sheet.end]);
    }
    for (reference, old) in refs {
        let new = *new_offsets
            .get(&old)
            .ok_or_else(|| invalid_error(BOUNDSHEET, "BoundSheet target is missing"))?;
        output[reference..reference + 4].copy_from_slice(
            &u32::try_from(new)
                .map_err(|_error| Error::InvalidData("BoundSheet offset exceeds u32".into()))?
                .to_le_bytes(),
        );
    }
    if output.len() > limits.max_workbook_bytes {
        return invalid(CHART, "rewritten Workbook exceeds limit");
    }
    Ok(output)
}

#[derive(Clone, Copy)]
pub(super) struct Range {
    pub(super) start: usize,
    pub(super) end: usize,
    pub(super) kind: u16,
    pub(super) body_start: usize,
    pub(super) body_end: usize,
}
#[derive(Clone)]
struct Sheet {
    index: usize,
    start: usize,
    end: usize,
    kind: u8,
    name: String,
}
fn workbook_records(input: &[u8]) -> Result<Records<'_>> {
    Records::new(
        input,
        BiffLimits {
            max_input_bytes: input.len().max(1),
            ..BiffLimits::default()
        },
    )
    .map_err(|e| Error::InvalidData(e.to_string()))
}

fn bindings(input: &[u8]) -> Result<(Vec<(usize, usize)>, Vec<Sheet>)> {
    let mut refs = Vec::new();
    for value in workbook_records(input)? {
        let value = value.map_err(|e| Error::InvalidData(e.to_string()))?;
        if value.kind().get() == EOF {
            break;
        }
        if value.kind().get() == BOUNDSHEET {
            let data = value.payload();
            if data.len() < 8 {
                return invalid(BOUNDSHEET, "BoundSheet is truncated");
            }
            refs.push((
                value.offset() + 4,
                u32_at(data, 0)? as usize,
                data[5],
                bound_sheet_name(data)?,
            ));
        }
    }
    let mut physical = refs
        .iter()
        .enumerate()
        .map(|(index, (_, start, kind, name))| (index, *start, *kind, name.clone()))
        .collect::<Vec<_>>();
    physical.sort_by_key(|v| v.1);
    if physical.is_empty()
        || physical.windows(2).any(|v| v[0].1 >= v[1].1)
        || physical.iter().any(|v| v.1 >= input.len())
    {
        return invalid(BOUNDSHEET, "invalid or missing BoundSheet offsets");
    }
    let sheets = physical
        .iter()
        .enumerate()
        .map(|(slot, (index, start, kind, name))| Sheet {
            index: *index,
            start: *start,
            end: physical.get(slot + 1).map_or(input.len(), |v| v.1),
            kind: *kind,
            name: name.clone(),
        })
        .collect();
    Ok((
        refs.into_iter().map(|(p, o, _, _)| (p, o)).collect(),
        sheets,
    ))
}
pub(super) fn ranges(input: &[u8]) -> Result<Vec<Range>> {
    ranges_with(input, BiffLimits::default().max_records)
}
pub(super) fn ranges_with(input: &[u8], max_records: usize) -> Result<Vec<Range>> {
    let mut out = Vec::new();
    let biff_limits = BiffLimits {
        max_records,
        max_input_bytes: input.len().max(1),
        ..BiffLimits::default()
    };
    let records =
        Records::new(input, biff_limits).map_err(|error| Error::InvalidData(error.to_string()))?;
    for record in records {
        let record = record.map_err(|error| Error::InvalidData(error.to_string()))?;
        let start = record.offset();
        let body_start = start
            .checked_add(4)
            .ok_or_else(|| Error::InvalidData("BIFF body offset overflow".into()))?;
        let end = start
            .checked_add(record.encoded().len())
            .ok_or_else(|| Error::InvalidData("BIFF record length overflow".into()))?;
        out.try_reserve(1)
            .map_err(|_error| Error::InvalidData("could not allocate BIFF ranges".into()))?;
        out.push(Range {
            start,
            end,
            kind: record.kind().get(),
            body_start,
            body_end: end,
        });
    }
    Ok(out)
}
#[cfg(test)]
fn sheet_object_ids(input: &[u8], sheet: &Sheet) -> Result<HashSet<u16>> {
    let bytes = input
        .get(sheet.start..sheet.end)
        .ok_or_else(|| invalid_error(BOUNDSHEET, "worksheet range is out of bounds"))?;
    let mut ids = HashSet::new();
    for value in ranges(bytes)? {
        if value.kind != OBJ {
            continue;
        }
        if let Some((_, id)) = parse_object(&bytes[value.body_start..value.body_end])? {
            ids.insert(id);
        }
    }
    Ok(ids)
}
pub(crate) fn parse_chart_object(data: &[u8]) -> Result<Option<u16>> {
    Ok(parse_object(data)?.and_then(|(kind, id)| (kind == 5).then_some(id)))
}
pub(crate) fn parse_object(data: &[u8]) -> Result<Option<(u16, u16)>> {
    let mut offset = 0;
    while offset < data.len() {
        let h = data
            .get(offset..offset + 4)
            .ok_or_else(|| invalid_error(OBJ, "truncated Obj subrecord"))?;
        let kind = u16::from_le_bytes([h[0], h[1]]);
        let len = usize::from(u16::from_le_bytes([h[2], h[3]]));
        offset += 4;
        let end = offset
            .checked_add(len)
            .ok_or_else(|| Error::InvalidData("Obj length overflow".into()))?;
        let body = data
            .get(offset..end)
            .ok_or_else(|| invalid_error(OBJ, "truncated Obj subrecord body"))?;
        if kind == 0x15 {
            if len != 18 {
                return invalid(OBJ, "FtCmo must contain 18 bytes");
            }
            return Ok(Some((u16_at(body, 0)?, u16_at(body, 2)?)));
        }
        offset = end;
    }
    Ok(None)
}
#[cfg(test)]
pub(crate) fn chart_object_record(id: u16) -> Result<Vec<u8>> {
    let mut body = Vec::new();
    body.extend(0x15u16.to_le_bytes());
    body.extend(18u16.to_le_bytes());
    body.extend(5u16.to_le_bytes());
    body.extend(id.to_le_bytes());
    body.extend(0x6011u16.to_le_bytes());
    body.extend([0; 12]);
    body.extend(0u16.to_le_bytes());
    body.extend(0u16.to_le_bytes());
    record(OBJ, &body)
}
pub(super) fn is_chart_bof(data: &[u8]) -> bool {
    data.len() >= 4
        && u16::from_le_bytes([data[0], data[1]]) == 0x0600
        && u16::from_le_bytes([data[2], data[3]]) == 0x0020
}
#[cfg(test)]
pub(super) fn chart_bof() -> Vec<u8> {
    bof_body(0x0020)
}
#[cfg(test)]
pub(crate) fn bof_body(kind: u16) -> Vec<u8> {
    let mut d = Vec::new();
    d.extend(0x0600u16.to_le_bytes());
    d.extend(kind.to_le_bytes());
    d.extend(0x0dbbu16.to_le_bytes());
    d.extend(0x07ccu16.to_le_bytes());
    d.extend(0u32.to_le_bytes());
    d.extend(6u32.to_le_bytes());
    d
}
